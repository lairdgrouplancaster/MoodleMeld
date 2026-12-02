"""Read the identities printed on packet pages and restore marked submissions."""

import base64
import hashlib
import json
import re
import unicodedata
import zlib
from collections import defaultdict
from contextlib import nullcontext
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path, PureWindowsPath

import pymupdf
import zxingcpp
from PIL import Image

from .feedback_sheet import add_marker_footer, make_feedback_sheet
from .page_codes import read_compact_page_id
from .pdf_pages import append_pages
from .progress import ProgressCallback, report


@dataclass
class Student:
    sid: int
    folder: str
    files: dict[str, list[int]]
    grade_page: int | None  # Physical, zero-based page in the marked copy, if scored
    scores: list[float | None]
    issues: list[str | None]


@dataclass
class Packet:
    pdf: Path
    digest: bytes
    questions: list[tuple[str, float]]
    students: list[Student]


def safe_component(value: str) -> bool:
    """Whether a single name can be restored on Windows, macOS and Linux."""
    return (
        isinstance(value, str)
        and bool(value.strip())
        and not value.endswith((".", " "))
        and not re.search(r'[<>:"/\\|?*\x00-\x1f\ud800-\udfff]', value)
        and not PureWindowsPath(value).is_reserved()
        and len(value.encode("utf-16-le")) <= 510
    )


def safe_name(value: str) -> str:
    if not safe_component(value):
        raise ValueError(f"Unsafe folder or filename in the index: {value!r}.")
    return value


def name_key(value: str) -> str:
    return unicodedata.normalize("NFC", safe_name(value)).casefold()


def _integer(value, name: str, limit: int) -> int:
    if type(value) is not int or not 1 <= value <= limit:
        raise ValueError(f"Invalid {name} in a printed page code: {value!r}.")
    return value


def _decode(page, rect, scale, *, threshold_scale=None):
    pix = page.get_pixmap(
        matrix=pymupdf.Matrix(scale, scale), colorspace=pymupdf.csGRAY,
        clip=rect, alpha=False, annots=True,
    )
    bitmap = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    if threshold_scale is not None:
        if threshold_scale > 1:
            bitmap = bitmap.resize((pix.width * threshold_scale, pix.height * threshold_scale),
                                   Image.Resampling.BILINEAR)
        bitmap = bitmap.point(lambda value: 255 if value >= 128 else 0)
    labels = []
    formats = (zxingcpp.BarcodeFormat.QRCode, zxingcpp.BarcodeFormat.RMQRCode,
               zxingcpp.BarcodeFormat.DataMatrix)
    for code in zxingcpp.read_barcodes(bitmap, formats=formats):
        if code.format == zxingcpp.BarcodeFormat.DataMatrix:
            identity = read_compact_page_id(code.bytes)
            if identity:
                labels.append(identity)
            continue
        tag = re.fullmatch(rb"MM1P:([0-9A-F]{16}):([0-9]+):([0-9]+):([0-9]+)", code.bytes)
        if tag:
            batch, sid, file_number, page_number = tag.groups()
            labels.append(["MM1", batch.decode("ascii").lower(), int(sid), "page",
                           int(file_number), int(page_number)])
            continue
        try:
            payload = json.loads(code.bytes)
        except (UnicodeError, ValueError):
            continue
        if isinstance(payload, list) and payload[:1] == ["MM1"]:
            labels.append(payload)
    return labels


def _page_label(page):
    box = page.rect
    corner = box & pymupdf.Rect(box.x1 - 180, box.y0, box.x1, box.y0 + 180)
    # A flattened code can be only one or two pixels per module. Reading a
    # low-resolution export near its native DPI avoids blurring those edges.
    for scale in (3, 4 / 3, 1, 2):
        labels = _decode(page, corner, scale)
        if labels:
            break
    if not labels:
        # Antialiasing in an image-only PDF can turn narrow black modules grey.
        # Restore their contrast in the header before looking elsewhere on the page.
        strip = corner & pymupdf.Rect(corner.x0, corner.y0, corner.x1, corner.y0 + 34)
        for render_scale, threshold_scale in ((3, 1), (3, 4), (1, 4)):
            labels = _decode(page, strip, render_scale, threshold_scale=threshold_scale)
            if labels:
                break
    if not labels:
        # At screen resolution the rule and the submission underneath can
        # interfere with detection. Sample just the small mark and its border.
        compact = box & pymupdf.Rect(box.x1 - 55, box.y0, box.x1, box.y0 + 26)
        labels = _decode(page, compact, 1, threshold_scale=4)
    if not labels:
        # Editors can rotate, scale or surround the original page with margins.
        scale = min(3, 3600 / max(box.width, box.height))
        labels = _decode(page, box, scale)
    if len(labels) != 1:
        raise ValueError(
            f"Page {page.number + 1} has {len(labels)} readable MoodleMeld codes. "
            "Check for a covered code or an extra page, or use a higher-quality saved copy."
        )
    return labels[0]


def _pairs(items, description):
    if not isinstance(items, list) or not items:
        raise ValueError(f"The printed index has no valid {description}.")
    for item in items:
        if not isinstance(item, list) or len(item) != 2:
            raise ValueError(f"Invalid {description} entry in the printed index.")
        yield item


@dataclass
class _SubmissionIndex:
    count: int
    folder: str
    file_count: int
    questions: list
    files: dict[int, tuple[str, int]] = field(default_factory=dict)
    filenames: set[str] = field(default_factory=set)

    def add_files(self, entries, first_file, page_limit):
        for number, (name, pages) in enumerate(_pairs(entries, "file list"), first_file):
            if number > self.file_count or number in self.files:
                raise ValueError(f"Unexpected or duplicate file number {number} in {self.folder!r}.")
            key = name_key(name)
            if key in self.filenames or not key.endswith(".pdf"):
                raise ValueError(f"Duplicate or non-PDF filename in {self.folder!r}: {name!r}.")
            self.filenames.add(key)
            self.files[number] = (name, _integer(pages, "source page count", page_limit))


def _index_questions(entries):
    if entries == []:
        return []  # An empty scheme in the printed index identifies annotation-only packets.
    questions = []
    labels = set()
    for question, maximum in _pairs(entries, "marking scheme"):
        if not isinstance(question, str) or not question.strip():
            raise ValueError("Empty question name in the printed index.")
        if question.casefold() in labels:
            raise ValueError(f"Duplicate question name {question!r} in the printed index.")
        labels.add(question.casefold())
        if type(maximum) not in (int, float) or not 0 < maximum <= 1e308:
            raise ValueError(f"Invalid maximum mark for {question!r} in the printed index.")
        questions.append((question, maximum))
    return questions


def _cover_contents(encoded):
    # The compressed index allows several students' exact paths to fit in one
    # printed QR. Bound the expanded size before reading the JSON.
    if not isinstance(encoded, str):
        raise ValueError("Invalid contents in the printed index.")
    try:
        decoder = zlib.decompressobj()
        raw = decoder.decompress(base64.b64decode(encoded, validate=True), 65537)
        if not decoder.eof or decoder.unused_data or len(raw) > 65536:
            raise ValueError("Incomplete or oversized index")
        data = json.loads(raw)
    except (ValueError, zlib.error) as exc:
        raise ValueError("The printed index contains unreadable data.") from exc
    if not isinstance(data, list) or len(data) != 2:
        raise ValueError("The printed index must contain questions and a list of submissions.")
    return data


def _read_index(label, limit, indexes):
    count = _integer(label[4], "submission count", limit)
    if label[3] == "index":
        # Each index in the first prototype described one submission.
        scheme = label[7]
        submissions = [[label[2], label[5], label[6]]]
    else:
        scheme, submissions = _cover_contents(label[5])
    questions = _index_questions(scheme)
    if not isinstance(submissions, list) or not submissions:
        raise ValueError("The printed index contains no submissions.")
    for row in submissions:
        if not isinstance(row, list) or len(row) not in (3, 5) or not isinstance(row[2], list):
            raise ValueError("Invalid submission entry in the printed index.")
        sid = _integer(row[0], "submission number", count)
        folder = safe_name(row[1])
        first_file, file_count = row[3:] if len(row) == 5 else (1, len(row[2]))
        file_count = _integer(file_count, "file count", limit)
        first_file = _integer(first_file, "first file number", file_count)
        index = indexes.get(sid)
        if index is None:
            index = indexes[sid] = _SubmissionIndex(count, folder, file_count, questions)
        elif (index.count, index.folder, index.file_count, index.questions) != (count, folder, file_count, questions):
            raise ValueError(f"The index entries for S{sid:03d} disagree.")
        index.add_files(row[2], first_file, limit)


def _field_tree(doc):
    """Locate canonical fields and detect a name reused by independent fields/widgets."""
    def children(xref, key):
        kind, value = doc.xref_get_key(xref, key)
        if kind == "xref":
            value = doc.xref_object(int(value.split()[0]))
        if not value.lstrip().startswith("["):
            return []
        return [int(ref) for ref in re.findall(r"(\d+)\s+\d+\s+R\b", value)]

    pending = children(doc.pdf_catalog(), "AcroForm/Fields")
    reachable = set()
    names, duplicates = set(), set()
    while pending:
        ref = pending.pop()
        if ref not in reachable:
            reachable.add(ref)
            kind, name = doc.xref_get_key(ref, "T")
            if kind == "string" and re.fullmatch(r"mm_\d+_q\d+", name):
                if name in names:
                    duplicates.add(name)
                names.add(name)
            pending.extend(children(ref, "Kids"))
    # A field can have two widgets at different positions or even on different
    # students' pages. A mark entered in either location may update both.
    names.clear()
    for page in doc:
        for widget in page.widgets() or ():
            name = widget.field_name
            if name in names:
                duplicates.add(name)
            names.add(name)
    return reachable, duplicates


def _stored_value_agrees(doc, widget):
    """Compare the widget's reported value with its named field's stored value."""
    ref = widget.xref
    value = doc.xref_get_key(ref, "V")
    seen = {ref}
    while doc.xref_get_key(ref, "T")[0] == "null":
        kind, parent = doc.xref_get_key(ref, "Parent")
        if kind != "xref":
            return False
        ref = int(parent.split()[0])
        if ref in seen:
            return False
        seen.add(ref)
        inherited = doc.xref_get_key(ref, "V")
        if inherited[0] != "null":
            if value[0] != "null" and inherited != value:
                return False
            value = inherited
    actual = widget.field_value
    if value[0] == "null":
        return actual in (None, "")
    return value[0] == "string" and value[1] == actual


def _score(widget, maximum):
    if widget.field_type != pymupdf.PDF_WIDGET_TYPE_TEXT:
        return None, "The mark field has an unexpected type."
    raw = "" if widget.field_value is None else str(widget.field_value).strip()
    if not raw:
        return None, "The mark field is blank."
    if len(raw) > 40 or not re.fullmatch(r"(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)", raw):
        return None, f"The saved value {raw[:40]!r} is not a decimal mark."
    value = Decimal(raw)
    if value < 0 or value > Decimal(str(maximum)):
        return None, f"The saved mark {raw} is outside 0 to {maximum:g}."
    return float(value), None


def _read_grades(page, sid, questions, reachable, duplicates):
    widgets = defaultdict(list)
    for widget in page.widgets() or ():
        if widget.xref in reachable:
            widgets[widget.field_name].append(widget)
    scores, issues = [], []
    for number, (_, maximum) in enumerate(questions, 1):
        name = f"mm_{sid}_q{number}"
        found = widgets[name]
        if name in duplicates or len(found) > 1:
            value, issue = None, "Multiple fields or widgets claim this mark."
        elif found:
            if _stored_value_agrees(page.parent, found[0]):
                value, issue = _score(found[0], maximum)
            else:
                value, issue = None, "The widget and its stored field disagree."
        else:
            value, issue = None, "The mark field is missing or flattened."
        scores.append(value)
        issues.append(issue)
    return scores, issues


def inspect_packet(pdf: Path, *, progress: ProgressCallback | None = None) -> Packet:
    """Verify every printed page identity before extracting scores or creating files."""
    pdf = Path(pdf)
    report(progress, "Opening the marked PDF…")
    data = pdf.read_bytes()
    digest = hashlib.sha256(data).digest()
    with pymupdf.open(stream=data, filetype="pdf") as doc:
        if doc.needs_pass or not doc.page_count:
            raise ValueError("Open an unencrypted, non-empty marked PDF.")
        pages, indexes, grades = {}, {}, {}
        index_kind = None
        cover_sheets = {}
        batch = None
        for page in doc:
            number = page.number + 1
            report(progress, f"Checking page {number} of {doc.page_count}", number, doc.page_count)
            label = _page_label(page)
            if len(label) < 4 or not isinstance(label[1], str) or not label[1]:
                raise ValueError(f"Malformed MoodleMeld code on page {page.number + 1}.")
            if batch is None:
                batch = label[1]
            elif label[1] != batch:
                raise ValueError(f"Page {page.number + 1} belongs to a different packet.")
            kind = label[3]
            if (kind == "contents" and len(label) == 6) or (kind == "index" and len(label) == 8):
                if index_kind is not None and kind != index_kind:
                    raise ValueError("The PDF mixes different types of printed index.")
                index_kind = kind
                if kind == "contents":
                    sheet = _integer(label[2], "index page number", doc.page_count)
                    if sheet in cover_sheets:
                        raise ValueError(f"Duplicate index page {sheet} on PDF pages {cover_sheets[sheet]} and {number}.")
                    cover_sheets[sheet] = number
                try:
                    _read_index(label, doc.page_count, indexes)
                except ValueError as exc:
                    raise ValueError(f"Index on PDF page {number}. {exc}") from exc
                continue
            sid = _integer(label[2], "submission number", doc.page_count)
            if kind == "page" and len(label) == 6:
                fileno = _integer(label[4], "file number", doc.page_count)
                pageno = _integer(label[5], "page number", doc.page_count)
                key = (sid, fileno, pageno)
                if key in pages:
                    message = (f"Duplicate page {pageno} in file {fileno} of S{sid:03d} "
                               f"on PDF pages {pages[key] + 1} and {number}.")
                    if sid in indexes and fileno in indexes[sid].files:
                        index = indexes[sid]
                        message += f" Check {index.folder}/{index.files[fileno][0]}."
                    raise ValueError(message)
                pages[key] = page.number
            elif kind == "grades" and len(label) == 4:
                if sid in grades:
                    raise ValueError(f"Duplicate marking sheet for S{sid:03d} "
                                     f"on PDF pages {grades[sid] + 1} and {number}.")
                grades[sid] = page.number
            else:
                raise ValueError(f"Malformed MoodleMeld code on page {page.number + 1}.")

        if not indexes:
            raise ValueError("The PDF has no readable submission index.")
        for sheet in range(1, len(cover_sheets) + 1):
            if sheet not in cover_sheets:
                raise ValueError(f"Missing page {sheet} of the printed index.")
        first_index = next(iter(indexes.values()))
        count, questions = first_index.count, first_index.questions
        if questions:
            report(progress, "Checking marking sheets…")
            reachable, duplicates = _field_tree(doc)
        students, folders = [], set()
        for sid in range(1, count + 1):
            if sid not in indexes:
                raise ValueError(f"Missing index entry for S{sid:03d}.")
            index = indexes.pop(sid)
            folder = index.folder
            if index.count != count or index.questions != questions:
                raise ValueError(f"The packet size or marking scheme differs on the index for {folder!r}.")
            if len(index.files) != index.file_count:
                raise ValueError(f"Missing files in the printed index for {folder!r}.")
            key = name_key(folder)
            if key in folders:
                raise ValueError(f"Two submissions have the same output folder {folder!r}.")
            folders.add(key)
            grade_page = None
            scores, issues = [], []
            if questions:
                if sid not in grades:
                    raise ValueError(f"Missing marking sheet for {folder!r}.")
                grade_page = grades.pop(sid)
                scores, issues = _read_grades(doc[grade_page], sid, questions, reachable, duplicates)
            file_pages = {}
            for file_no in range(1, index.file_count + 1):
                name, page_count = index.files[file_no]
                order = []
                for number in range(1, page_count + 1):
                    identity = (sid, file_no, number)
                    if identity not in pages:
                        raise ValueError(f"Missing page {number} of {page_count} in {folder}/{name}.")
                    order.append(pages.pop(identity))
                file_pages[name] = order
            students.append(Student(sid, folder, file_pages, grade_page, scores, issues))
        if indexes or grades or pages:
            raise ValueError("The PDF contains additional pages absent from its printed indexes.")
    return Packet(pdf, digest, questions, students)


def _write_submission(source, order, sheet, target, marker_initials):
    with pymupdf.open() as output:
        # Copy adjacent pages together to retain links within the source file.
        # Reordered packets can require more than one copy range.
        first = last = order[0]
        for number in order[1:]:
            if number != last + 1:
                append_pages(output, source, first, last, final=False)
                first = number
            last = number
        append_pages(output, source, first, last)
        if sheet is not None:
            append_pages(output, sheet, 0, len(sheet) - 1, links=False, widgets=False)
        elif marker_initials:
            add_marker_footer(output[0], marker_initials)
        output.save(target, garbage=4, deflate=True)


def export_pdfs(
    packet: Packet, destination: Path, scores: dict[int, list[float]], *, marker_initials: str = "",
    progress: ProgressCallback | None = None,
) -> None:
    """Write to a private empty staging directory; publish after all outputs succeed."""
    data = packet.pdf.read_bytes()
    if hashlib.sha256(data).digest() != packet.digest:
        raise ValueError("The marked PDF changed after checking. Open the saved copy again.")
    destination = Path(destination)
    destination.mkdir(parents=True, exist_ok=True)
    if any(destination.iterdir()):
        raise ValueError("The destination for restored PDFs must be empty.")
    with pymupdf.open(stream=data, filetype="pdf") as source:
        total = len(packet.students)
        for number, student in enumerate(packet.students, 1):
            report(progress, f"Saving feedback for submission {number} of {total}", number, total)
            folder = destination / student.folder
            folder.mkdir()
            feedback_sheet = (make_feedback_sheet(source, student, packet.questions, scores[student.sid],
                                                  marker_initials=marker_initials)
                              if packet.questions else nullcontext(None))
            with feedback_sheet as sheet:
                for name, order in student.files.items():
                    target = folder / name
                    if target.exists():
                        raise ValueError(f"Filename collision while restoring {target}.")
                    try:
                        _write_submission(source, order, sheet, target, marker_initials)
                    except Exception as exc:
                        reason = str(exc) or type(exc).__name__
                        raise ValueError(f"Could not export {student.folder}/{name}.\n{reason}") from exc
