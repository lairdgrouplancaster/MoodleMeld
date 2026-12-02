"""Build a self-contained marking PDF from Moodle submissions."""

import base64
import html
import io
import json
import os
import re
import tempfile
import uuid
import zlib
from pathlib import Path

import pymupdf
import qrcode
import zxingcpp
from qrcode.exceptions import DataOverflowError

from .marking_layout import MARKING_PROMPT, SCORE_TABLE_TOP, score_row_height, total_top
from .page_codes import compact_page_id
from .pdf_pages import append_pages
from .preferences import DEFAULT_MAX_PDFS_PER_STUDENT
from .progress import ProgressCallback, report
from .student_identity import student_label
from .submissions import check_pdf_count
from .unpack import name_key


INK = (0.10, 0.17, 0.23)
TEAL = (0.04, 0.37, 0.36)
RULE = (0.77, 0.83, 0.84)
ROW_FILL = (0.94, 0.97, 0.97)
A4_WIDTH = 210 * 72 / 25.4
A4_HEIGHT = 297 * 72 / 25.4
HEADER_HEIGHT = 21


def _text(page, x, y, text, size, *, color=INK, bold=False):
    page.insert_text(
        (x, y), text, fontsize=size, fontname="hebo" if bold else "helv", color=color
    )


def _label(page, rect, text, size=12):
    # MuPDF's HTML writer provides font fallback for names outside Latin-1.
    content = html.escape(text)
    css = f"* {{margin:0; font-family:sans-serif; font-size:{size}pt; color:#192b3b}}"
    height, _ = page.insert_htmlbox(rect, content, css=css, scale_low=0.72)
    if height < 0:
        raise ValueError(f"The label {text!r} is too long for the marking sheet.")


def _qr(page, record, size, inset=8):
    code = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=4, border=4)
    code.add_data(json.dumps(record, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))
    try:
        code.make(fit=True)
    except DataOverflowError as exc:
        raise ValueError("The submission index is too large for one printed QR code.") from exc
    if size / (code.modules_count + 2 * code.border) < 1.15:
        raise ValueError("The index QR code is too dense. Use shorter labels or fewer files.")
    stream = io.BytesIO()
    code.make_image(fill_color="black", back_color="white").save(stream, format="PNG")
    right = page.rect.width - inset
    page.insert_image((right - size, inset, right, inset + size), stream=stream.getvalue())


def _heading(page, title, sid, count):
    _text(page, 42, 53, "MoodleMeld", 13, color=TEAL, bold=True)
    _text(page, 42, 98, title, 30, bold=True)
    _text(page, 43, 125, f"Submission S{sid:03d}   /   {count} submissions", 12)
    page.draw_line((42, 165), (553, 165), width=1.3, color=TEAL)


def _table_header(page, y, left, right):
    page.draw_rect((42, y, 553, y + 24), color=None, fill=ROW_FILL)
    _text(page, 50, y + 16, left, 10, color=TEAL, bold=True)
    _text(page, 473, y + 16, right, 10, color=TEAL, bold=True)
    return y + 24


def _wrap_cell(text, width, font):
    """Wrap even a Moodle filename with no spaces, preserving every character."""
    lines = []
    start = 0
    used = 0
    for end, advance in enumerate(font.char_lengths(text, fontsize=9.5)):
        if used + advance > width and end > start:
            lines.append(text[start:end])
            start, used = end, 0
        used += advance
    lines.append(text[start:])
    return lines


def _cover_rows(files, student, font, show_filenames, first_file):
    rows = []
    for number, (filename, pages) in enumerate(files, first_file):
        student_lines = _wrap_cell(student, 235, font) if number == first_file else []
        file_lines = _wrap_cell(filename if show_filenames else f"File {number}", 244, font)
        height = 13 * max(len(student_lines), len(file_lines)) + 5
        rows.append((student_lines, file_lines, pages, height))
    return rows


def _cover_code(batch, sheet, count, questions, entries):
    data = json.dumps([questions, entries], ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    packed = base64.b64encode(zlib.compress(data)).decode("ascii")
    record = ["MM1", batch, sheet, "contents", count, packed]
    code = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=4, border=4)
    code.add_data(json.dumps(record, separators=(",", ":")).encode("ascii"))
    # Plan with the QR's true module count; keep the quiet zone in the measurement.
    try:
        version = code.best_fit()
    except DataOverflowError:
        return record, float("inf")
    modules = 17 + version * 4 + code.border * 2
    return record, modules


def _draw_cell(page, x, y, width, lines):
    for line in lines:
        _label(page, (x, y, x + width, y + 15), line, 9.5)
        y += 13


def _identity_stamps(stamps, submissions, show_names, show_numbers):
    """Typeset each selected identity once, before any pages are copied from this PDF."""
    pages = {}
    css = ("* {margin:0; font:10pt sans-serif; line-height:1.15; overflow-wrap:break-word; color:#0a5e5c}"
           "body {padding-top:3.25pt}")
    for sid, (folder, _) in enumerate(submissions, 1):
        identity = student_label(folder, show_names, show_numbers)
        if identity:
            stamp = stamps.new_page(width=360, height=19)
            stamp.insert_htmlbox(stamp.rect, html.escape(identity), css=css)
            pages[sid] = stamp.number
    return pages


def _index_pages(index_pdf, batch, entries, questions, show_names=False, show_numbers=False):
    font = pymupdf.Font("helv")
    titles = {}
    for sid, folder, _ in entries:
        identity = student_label(folder, show_names, show_numbers)
        titles[sid] = f"S{sid:03d}" + (f" · {identity}" if identity else "")
    rubric = "    ·    ".join(f"{label} / {maximum:g}" for label, maximum in questions)
    rubric_lines = _wrap_cell(rubric, 379, font)
    heading_end = 88 + 13 * len(rubric_lines) + 5
    total = len(entries)
    file_count = sum(len(files) for _, _, files in entries)
    sheets = []
    student_index = offset = 0
    while student_index < total:
        blocks, records = [], []
        height = 0
        while student_index < total:
            sid, folder, files = entries[student_index]

            def fit(end):
                if heading_end + 19 + height + (end - offset) * 18 > A4_HEIGHT - 28:
                    return None  # Every file takes at least one 18-point row.
                part = files[offset:end]
                rows = _cover_rows(part, titles[sid], font, show_names and show_numbers, offset + 1)
                new_height = height + sum(row[-1] for row in rows)
                entry = [sid, folder, part]
                if offset or end < len(files):
                    # Both ends of the file range can be checked after reordering,
                    # including when the last cover and its work are both missing.
                    entry.extend([offset + 1, len(files)])
                code, modules = _cover_code(batch, len(sheets) + 1, total, questions, records + [entry])
                qr_size = modules * 1.45
                if not blocks and qr_size > 158 and modules * 1.15 <= 158:
                    qr_size = 158
                top = max(heading_end, 14 + qr_size)
                if qr_size > 158 or top + 19 + new_height > A4_HEIGHT - 28:
                    return None
                return end, rows, entry, code, qr_size, top, new_height

            # Try the original complete record first. A partial record needs
            # extra range metadata and can occupy more QR modules.
            best = fit(len(files))
            if best is None and not blocks:
                for end in range(offset + 1, len(files)):
                    candidate = fit(end)
                    if candidate is None:
                        break
                    best = candidate
            if best is None:
                if blocks:
                    break
                raise ValueError(f"The filename or question labels for {folder!r} exceed one index page.")
            end, rows, entry, record, size, table_top, height = best
            blocks.append((sid, rows))
            records.append(entry)
            if end < len(files):
                offset = end
                break
            student_index += 1
            offset = 0
        sheets.append((blocks, record, size, table_top))

    navigation = []
    for sheet, (group, record, size, y) in enumerate(sheets, 1):
        page = index_pdf.new_page(width=A4_WIDTH, height=A4_HEIGHT)
        _text(page, 28, 28, "MoodleMeld", 10, color=TEAL, bold=True)
        _text(page, 28, 51, "Submission index", 21, bold=True)
        summary = f"{total} submission{'s' if total != 1 else ''}   ·   {file_count} PDF{'s' if file_count != 1 else ''}"
        if len(sheets) > 1:
            summary += f"   ·   Index page {sheet} of {len(sheets)}"
        _text(page, 28, 68, summary, 10)
        _text(page, 28, 86, "Maximum marks" if questions else "Annotation-only marking", 9.5,
              color=TEAL, bold=True)
        _draw_cell(page, 28, 88, 388, rubric_lines)
        _qr(page, record, size, inset=8)
        page.draw_rect((24, y, 571, y + 19), color=None, fill=ROW_FILL)
        for x, title in [(28, "Submission (select to open)"), (273, "Original PDF" if show_names and show_numbers else "File"),
                         (531, "Pages")]:
            _text(page, x, y + 13, title, 9.5, color=TEAL, bold=True)
        y += 19
        for sid, rows in group:
            top = y
            for student_lines, file_lines, pages, height in rows:
                _draw_cell(page, 28, y + 2, 241, student_lines)
                _draw_cell(page, 273, y + 2, 252, file_lines)
                _text(page, 531, y + 13, str(pages), 9.5)
                y += height
            page.draw_line((24, y), (571, y), color=RULE, width=0.45)
            navigation.append((page.number, pymupdf.Rect(24, top, 571, y), sid))
    return navigation, list(titles.values())


def _link_submissions(packet, navigation, titles, first_pages, cover_count):
    # The final packet now contains every destination. Bookmarks use one-based pages.
    page_numbers = [cover_count + first + 1 for first in first_pages]
    packet.set_toc([[1, title, number] for title, number in zip(titles, page_numbers)])
    pdf = pymupdf._as_pdf_document(packet)
    # MuPDF converts the displayed top-left to PDF coordinates, including the
    # target page's rotation and crop offsets. A null zoom keeps the reader's zoom.
    destinations = [f"#page={number}&zoom=nan,0,0" for number in page_numbers]
    for cover, rect, sid in navigation:
        packet[cover]._pdf_page().pdf_create_link(pymupdf.mupdf.FzRect(*rect), destinations[sid - 1])
    for bookmark, destination in zip(packet.get_outline_xrefs(), destinations):
        pdf.pdf_load_object(bookmark).pdf_dict_puts("A", pdf.pdf_new_action_from_link(destination))


def _grading_page(packet, batch, sid, count, questions, identity_stamp):
    page = packet.new_page(width=A4_WIDTH, height=A4_HEIGHT)
    _heading(page, "Marking sheet", sid, count)
    if identity_stamp is not None:
        page.show_pdf_page(identity_stamp.rect + (43, 132, 43, 132),
                           identity_stamp.parent, identity_stamp.number)
    _qr(page, ["MM1", batch, sid, "grades"], 95, inset=18)
    _text(page, 42, 195, MARKING_PROMPT, 12)
    _table_header(page, 222, "Question", "Maximum")
    _text(page, 370, 238, "Score", 10, color=TEAL, bold=True)
    row_height = score_row_height(len(questions))
    field_height = min(29, row_height - 8)
    for number, (label, maximum) in enumerate(questions, 1):
        y = SCORE_TABLE_TOP + (number - 1) * row_height
        field_top = y + (row_height - field_height) / 2 - 1
        _label(page, (50, field_top + 1, 354, field_top + field_height + 3), label, 13)
        _text(page, 473, y + row_height / 2 + 4.5, str(maximum), 13)
        widget = pymupdf.Widget()
        widget.field_type = pymupdf.PDF_WIDGET_TYPE_TEXT
        widget.field_name = f"mm_{sid}_q{number}"
        widget.field_label = f"{label} (maximum {maximum})"
        widget.rect = pymupdf.Rect(370, field_top, 446, field_top + field_height)
        widget.text_font = "Helv"
        widget.text_fontsize = 14
        widget.border_color = TEAL
        widget.border_width = 1
        widget.fill_color = (1, 1, 1)
        widget.script_change = (
            "var score = String(event.value).replace(/^\\s+|\\s+$/g, '');\n"
            "if (score !== '' && (!/^(?:[0-9]+(?:\\.[0-9]*)?|\\.[0-9]+)$/.test(score)"
            f" || Number(score) > {json.dumps(maximum)})) {{\n"
            "  event.rc = false;\n"
            f"  app.alert('Enter a number between 0 and {maximum}.');\n"
            "}"
        )
        page.add_widget(widget)
        page.draw_line((42, y + row_height), (553, y + row_height), color=RULE, width=0.5)

    # The returned sheet prints its total and submission identifier in this gap.
    results_y = total_top(len(questions))
    _text(page, 42, results_y + 87, "Feedback", 13, color=TEAL, bold=True)
    feedback = pymupdf.Widget()
    feedback.field_type = pymupdf.PDF_WIDGET_TYPE_TEXT
    feedback.field_flags = pymupdf.PDF_TX_FIELD_IS_MULTILINE
    feedback.field_name = f"mm_{sid}_feedback"
    feedback.field_label = "Feedback for the student"
    feedback.rect = pymupdf.Rect(42, results_y + 96, 553, 802)
    feedback.text_font = "Helv"
    feedback.text_fontsize = 11
    feedback.border_color = TEAL
    feedback.border_width = 1
    annot = page.add_widget(feedback)
    # PDF editors regenerate field appearances using the AcroForm's default
    # resources. MuPDF initially registers Helv only in each widget appearance.
    form = page._pdf_page().doc().pdf_trailer().pdf_dict_getp("Root/AcroForm")
    if form.pdf_dict_getp("DR/Font/Helv").pdf_is_null():
        helvetica = annot.this.pdf_annot_obj().pdf_dict_getp("AP/N/Resources/Font/Helv")
        form.pdf_dict_putp("DR/Font/Helv", helvetica)


def _draw_data_matrix(page, bitmap, rect, module_size):
    # A single vector path keeps module edges sharp when editors rasterise the
    # page. Adjacent dark modules in each row share a rectangle.
    height, width = bitmap.shape
    pixels = bytes(bitmap)
    shape = page.new_shape()
    for row in range(height):
        top = rect.y0 + row * module_size
        for run in re.finditer(b"\x00+", pixels[row * width:(row + 1) * width]):
            left = rect.x0 + run.start() * module_size
            right = rect.x0 + run.end() * module_size
            shape.draw_rect((left, top, right, top + module_size))
    shape.finish(color=None, fill=(0, 0, 0), width=0)
    shape.commit()


def _page_id_strip(band, batch, sid, file_number, page_number, page_count):
    record = compact_page_id(batch, sid, file_number, page_number)
    if record is not None:
        # ECC 200 version 27 is 26 by 12 modules, plus its quiet zone.
        code = zxingcpp.create_barcode(record, zxingcpp.BarcodeFormat.DataMatrix, version=27)
        module_size = 1.5
    else:
        # Longer file, page or student numbers use the rectangular QR.
        record = f"MM1P:{batch.upper()}:{sid}:{file_number}:{page_number}"
        code = zxingcpp.create_barcode(record, zxingcpp.BarcodeFormat.RMQRCode, version=34)
        module_size = 1.25
    vector = code.format == zxingcpp.BarcodeFormat.DataMatrix
    scale = 1 if vector else 4
    bitmap = zxingcpp.write_barcode_to_image(code, scale=scale)
    height, width = bitmap.shape
    code_height = height / scale * module_size
    code_width = width / scale * module_size
    top = round((band.rect.height - code_height) / 2)
    # A 3-point grid puts the left edge on whole pixels at both 72 and 96 dpi.
    left = 3 * round((band.rect.width - 8 - code_width) / 3)
    rect = pymupdf.Rect(left, top, left + code_width, top + code_height)
    label = f"S{sid:03d}   File {file_number}   Page {page_number}/{page_count}"
    if pymupdf.get_text_length(label, fontsize=10) > rect.x0 - 12:
        label = f"S{sid:03d} F{file_number} P{page_number}"
    if pymupdf.get_text_length(label, fontsize=10) > rect.x0 - 12:
        raise ValueError(f"Page {page_number} of submission S{sid:03d} is too narrow for its ID.")
    band.draw_rect(band.rect, fill=(1, 1, 1), color=None)
    band.draw_line((0, HEADER_HEIGHT - 0.5), (band.rect.width, HEADER_HEIGHT - 0.5), color=RULE, width=0.5)
    _text(band, 8, 14, label, 10, color=TEAL)
    if vector:
        _draw_data_matrix(band, bitmap, rect, module_size)
    else:
        dots = pymupdf.Pixmap(pymupdf.csGRAY, width, height, bytes(bitmap), False)
        band.insert_image(rect, pixmap=dots)
    return pymupdf.Rect(20 + pymupdf.get_text_length(label, fontsize=10), 1, rect.x0 - 8, HEADER_HEIGHT - 1)


def _scaled_array(values, scale):
    """Scale PDF coordinates, including the separate strokes of an ink annotation."""
    result = values.pdf_copy_array()
    for i in range(values.pdf_array_len()):
        item = values.pdf_array_get(i)
        if item.pdf_is_number():
            result.pdf_array_put_real(i, item.pdf_to_real() * scale)
        elif item.pdf_is_array():
            result.pdf_array_put(i, _scaled_array(item, scale))
    return result


def _scale_destination(dest, page_scales):
    """A local link's coordinates belong to its target page."""
    target_scale = page_scales.get(dest.pdf_array_get(0).pdf_to_num())
    kind = dest.pdf_array_get(1).pdf_to_name()
    coords = {"XYZ": 2, "FitH": 1, "FitBH": 1, "FitV": 1, "FitBV": 1, "FitR": 4}
    result = dest.pdf_copy_array()
    if target_scale is not None:
        for i in range(2, min(2 + coords.get(kind, 0), dest.pdf_array_len())):
            item = dest.pdf_array_get(i)
            if item.pdf_is_number():
                result.pdf_array_put_real(i, item.pdf_to_real() * target_scale)
    return result


def _scale_annotations(page, scale, page_scales):
    # Annotation appearances already fit their Rect. Transform their editable
    # geometry as well, so editors see the same region when updating the mark.
    annots = page._pdf_page().obj().pdf_dict_gets("Annots")
    for i in range(annots.pdf_array_len()):
        annot = annots.pdf_array_get(i)
        for key in ("Rect", "QuadPoints", "InkList", "Vertices", "Path", "L", "CL", "RD", "Border", "CO"):
            values = annot.pdf_dict_gets(key)
            if values.pdf_is_array():
                annot.pdf_dict_puts(key, _scaled_array(values, scale))
        border = annot.pdf_dict_gets("BS")
        if border.pdf_is_dict():
            border = border.pdf_copy_dict()
            width = border.pdf_dict_gets("W")
            if width.pdf_is_number():
                border.pdf_dict_puts("W", pymupdf.mupdf.pdf_new_real(width.pdf_to_real() * scale))
            dash = border.pdf_dict_gets("D")
            if dash.pdf_is_array():
                border.pdf_dict_puts("D", _scaled_array(dash, scale))
            annot.pdf_dict_puts("BS", border)
        dest = annot.pdf_dict_gets("Dest")
        if dest.pdf_is_array():
            annot.pdf_dict_puts("Dest", _scale_destination(dest, page_scales))
        action = annot.pdf_dict_gets("A")
        if action.pdf_dict_gets("S").pdf_to_name() == "GoTo":
            dest = action.pdf_dict_gets("D")
            if dest.pdf_is_array():
                action = action.pdf_copy_dict()
                action.pdf_dict_puts("D", _scale_destination(dest, page_scales))
                annot.pdf_dict_puts("A", action)


def _tag_page(packet, index, batch, sid, file_number, page_number, page_count, page_scales, identity_stamp=None):
    page = packet[index]
    rotation = page.rotation
    page.set_rotation(0)
    # Work in the source PDF's unrotated coordinate system, including crop
    # offsets. The content, annotation coordinates and visible box all scale
    # about the same origin. The added strip remains a fixed physical height.
    visible = page.rect * ~page.transformation_matrix
    scale = page_scales[page.xref]
    page.wrap_contents()
    transform = f"q\n{scale:.12f} 0 0 {scale:.12f} 0 0 cm\n"
    pymupdf.TOOLS._insert_contents(page, transform.encode("ascii"), False)
    pymupdf.TOOLS._insert_contents(page, b"\nQ\n", True)
    _scale_annotations(page, scale, page_scales)
    visible *= pymupdf.Matrix(scale, scale)
    margins = {
        0: (0, 0, 0, 1),
        90: (-1, 0, 0, 0),
        180: (0, -1, 0, 0),
        270: (0, 0, 1, 0),
    }
    visible += tuple(side * HEADER_HEIGHT for side in margins[rotation])
    page.set_mediabox(visible)
    page.set_rotation(rotation)
    derotate = page.derotation_matrix
    strip = pymupdf.Rect(0, 0, A4_WIDTH, HEADER_HEIGHT) * derotate
    page.set_rotation(0)
    with pymupdf.open() as header:
        band = header.new_page(width=A4_WIDTH, height=HEADER_HEIGHT)
        name_box = _page_id_strip(band, batch, sid, file_number, page_number, page_count)
        page.show_pdf_page(strip, header, rotate=rotation)
    if identity_stamp is not None:
        name_box.x1 = min(name_box.x1, name_box.x0 + identity_stamp.rect.width)
        page.show_pdf_page(name_box * derotate, identity_stamp.parent, identity_stamp.number, rotate=rotation)
    page.set_rotation(rotation)


def _validate_inputs(submissions, questions, max_pdfs_per_student):
    if not submissions:
        raise ValueError("Choose at least one Moodle submission.")
    if len(questions) > 12:
        raise ValueError("The marking sheet supports up to 12 questions.")
    for label, maximum in questions:
        if not isinstance(label, str) or not label.strip():
            raise ValueError("Give each question a name.")
        if type(maximum) not in (int, float) or not 0 < maximum <= 1e308:
            raise ValueError(f"Enter a finite positive maximum for {label!r}.")
        if len(str(maximum)) > 10:
            raise ValueError(f"The maximum for {label!r} is too long to display.")
    if len({label.casefold() for label, _ in questions}) != len(questions):
        raise ValueError("Use a distinct name for each question.")
    seen = set()
    for folder, paths in submissions:
        key = name_key(folder)
        if key in seen:
            raise ValueError(f"Duplicate Moodle folder name: {folder}")
        seen.add(key)
        check_pdf_count(folder, len(paths), max_pdfs_per_student)
        keys = [name_key(Path(path).name) for path in paths]
        if not all(key.endswith(".pdf") for key in keys):
            raise ValueError(f"Only PDF files can be included in {folder}.")
        if len(set(keys)) != len(paths):
            raise ValueError(f"Two PDF filenames in {folder} match. Give each file a distinct name.")


def _add_submission_file(packet, folder, path, batch, sid, file_number, identity_stamp, progress):
    filename = Path(path).name
    file_label = f"{folder}/{filename}"
    location = file_label

    def report_page(action, page_number):
        nonlocal location
        location = f"{file_label}, page {page_number} of {count}"
        report(progress, f"{action} — {location}", page_number, count)

    report(progress, f"Opening {file_label}")
    try:
        with pymupdf.open(path) as source:
            if not source.is_pdf or source.needs_pass or source.page_count == 0:
                raise ValueError("Choose a readable, unlocked PDF containing at least one page.")
            count = source.page_count
            start = len(packet)
            # Import the whole file together so links between its pages keep their targets.
            report(progress, f"Importing {file_label}")
            append_pages(packet, source, 0, count - 1,
                         on_link_page=lambda number: report_page("Copying links", number))
            # The ratio to A4 cancels the original UserUnit. Use standard units in
            # the packet so all viewers agree on its page sizes and link coordinates.
            page_scales = {}
            for offset in range(count):
                report_page("Reading page sizes", offset + 1)
                index = start + offset
                xref = packet.page_xref(index)
                packet.xref_set_key(xref, "UserUnit", "1")
                page_scales[xref] = A4_WIDTH / packet[index].rect.width
            for offset in range(count):
                report_page("Adding page headers", offset + 1)
                _tag_page(packet, start + offset, batch, sid, file_number, offset + 1, count,
                          page_scales, identity_stamp)
            location = file_label
    except Exception as exc:
        reason = str(exc) or type(exc).__name__
        raise ValueError(f"Could not process {location}.\n{reason}") from exc
    return filename, count


def create_packet(
    submissions: list[tuple[str, list[Path]]],
    questions: list[tuple[str, int | float]],
    destination: Path,
    *,
    show_student_names: bool = False,
    show_student_numbers: bool = False,
    max_pdfs_per_student: int = DEFAULT_MAX_PDFS_PER_STUDENT,
    progress: ProgressCallback | None = None,
) -> None:
    """Write an indexed, interactive packet without modifying the source PDFs."""
    _validate_inputs(submissions, questions, max_pdfs_per_student)
    destination = Path(destination)
    if destination.resolve() in {Path(p).resolve() for _, paths in submissions for p in paths}:
        raise ValueError("Choose a destination separate from the original submissions.")
    batch = uuid.uuid4().hex[:16]
    total = len(submissions)
    with pymupdf.open() as packet, pymupdf.open() as index_pdf, pymupdf.open() as stamps:
        entries = []
        first_pages = []
        stamp_pages = _identity_stamps(stamps, submissions, show_student_names, show_student_numbers)
        for sid, (folder, paths) in enumerate(submissions, 1):
            report(progress, f"Adding submission {sid} of {total}", sid, total)
            first_pages.append(len(packet))
            identity_stamp = stamps[stamp_pages[sid]] if sid in stamp_pages else None
            files = []
            for file_number, path in enumerate(paths, 1):
                files.append(_add_submission_file(packet, folder, path, batch, sid, file_number,
                                                  identity_stamp, progress))
            entries.append((sid, folder, files))
            if questions:
                _grading_page(packet, batch, sid, len(submissions), questions, identity_stamp)
        report(progress, "Building the submission index…")
        navigation, titles = _index_pages(index_pdf, batch, entries, questions, show_student_names, show_student_numbers)
        packet.insert_pdf(index_pdf, start_at=0)
        _link_submissions(packet, navigation, titles, first_pages, len(index_pdf))
        packet.set_page_labels([{"startpage": 0, "prefix": "", "style": "D", "firstpagenum": 1}])
        packet.set_metadata({"title": "MoodleMeld marking packet", "creator": "MoodleMeld"})
        with tempfile.NamedTemporaryFile(dir=destination.parent, delete=False) as tmp:
            temporary = Path(tmp.name)
        try:
            report(progress, "Writing the marking PDF…")
            packet.save(temporary, garbage=3, deflate=True)
            os.replace(temporary, destination)
        finally:
            temporary.unlink(missing_ok=True)
