"""Regressions for annotated, flattened and rearranged marking packets."""

import os
import re
import shutil
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

import pymupdf
import pytest
from PIL import Image, ImageChops

from moodlemeld import workflow
from moodlemeld.packet import _tag_page, create_packet
from moodlemeld.page_codes import compact_page_id, read_compact_page_id
from moodlemeld.unpack import _page_label
from moodlemeld.workflow import _student_details, export_packet, inspect_packet, meld


QUESTIONS = [("1(a)", 10), ("Reasoning", 5)]
EXPECTED = {1: [0, 4.5], 2: [10, 5]}
COMMENTS = {
    1: "Good choice of method.\r\nExplain the final step.",
    2: "Clear diagram.\r\nCheck the units.",
}
CURIE = "Curie Marie_00456_assignsubmission"
EINSTEIN = "Einstein Albert_123_assignsubmission"
A4_WIDTH_PT = 210 * 72 / 25.4


@pytest.fixture
def packet(tmp_path):
    inputs = tmp_path / "submissions"
    for student, folder_name, names in [("Student 01", CURIE, ["answer.pdf", "working.pdf"]),
                                        ("Student 02", EINSTEIN, ["answer.pdf"])]:
        folder = inputs / folder_name
        folder.mkdir(parents=True)
        for name in names:
            with pymupdf.open() as source:
                for i in range(2):
                    page = source.new_page()
                    page.insert_text((50, 120), f"{student}, {name}, page {i + 1}")
                source.set_page_labels([{"startpage": 0, "prefix": "Appendix ", "style": "r"}])
                source.save(folder / name)
    archive = tmp_path / "submissions.zip"
    with ZipFile(archive, "x") as zipped:
        for file in inputs.glob("*/*.pdf"):
            zipped.write(file, file.relative_to(tmp_path))
    path = tmp_path / "packet.pdf"
    meld(archive, QUESTIONS, path)
    return path


def mark_copy(source, dest, *, over_limit=False):
    with pymupdf.open(source) as doc:
        for page in doc:
            fields = list(page.widgets() or ())
            if fields:
                sid = fields[0].field_name.split("_")[1]
                note = page.add_text_annot((75, 660), f"Feedback for student {sid}")
                note.update()
                ink = page.add_ink_annot([[(80, 340), (90, 378), (126, 420)],
                                          [(65, 690), (96, 676), (120, 709)]])
                ink.set_colors(stroke=(1, 0, 0))
                ink.set_border(width=3)
                ink.update()
            for field in fields:
                _, sid, number = field.field_name.split("_")
                if number == "feedback":
                    field.field_value = COMMENTS[int(sid)]
                else:
                    mark = EXPECTED[int(sid)][int(number[1:]) - 1]
                    field.field_value = str(11 if over_limit and field.field_name == "mm_1_q1" else mark)
                field.update()
            if "Student 01, answer.pdf, page 1" in page.get_text():
                page.add_highlight_annot(page.search_for("Student 01"))
        doc.save(dest)


def assert_feedback_marks(sheet, marks, *, editable_source=None):
    text = " ".join(sheet.get_text().split())
    if editable_source is None:
        assert "Final marks" in text
        for (label, maximum), mark in zip(QUESTIONS, marks, strict=True):
            assert label in text
            assert f"{mark:g} / {maximum:g}" in text
    else:
        fields = sorted((w for w in editable_source.widgets() if "_q" in w.field_name),
                        key=lambda w: w.rect.y0)
        for field, mark in zip(fields, marks, strict=True):
            assert sheet.get_text(clip=field.rect).strip() == f"{mark:g}"
            blocks = sheet.get_text("dict", clip=field.rect)["blocks"]
            span_sizes = [span["size"] for block in blocks for line in block.get("lines", ())
                          for span in line["spans"]]
            assert min(span_sizes) >= 12  # One- and two-digit marks remain readable.
    assert "Total" in text
    assert f"{sum(marks):g} / 15" in text
    assert not list(sheet.widgets())
    # The handwritten feedback survives even if the viewer rasterised it.
    for region in [(70, 335, 132, 427), (60, 670, 127, 715)]:
        ink = sheet.get_pixmap(clip=pymupdf.Rect(region), alpha=False)
        red, green, _ = Image.frombytes("RGB", (ink.width, ink.height), ink.samples).split()
        assert sum(ImageChops.subtract(red, green).histogram()[175:]) > 50


def assert_compact_page_code(page, strip_height):
    # Measure the printed modules, independent of whether they are vectors or an image.
    right_half = pymupdf.Rect(page.rect.width / 2, 0, page.rect.width, strip_height)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(4, 4), clip=right_half, colorspace=pymupdf.csGRAY)
    gray = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    box = gray.point(lambda shade: 255 if shade < 128 else 0).getbbox()
    assert box is not None
    left, top, right, bottom = box
    assert (right - left) / 4 <= 39.25 and (bottom - top) / 4 <= 18.25
    assert (pix.y + top) / 4 >= 1 and strip_height - (pix.y + bottom) / 4 >= 1
    assert page.rect.width - (pix.x + right) / 4 >= 6.5


@pytest.mark.parametrize("folder_rename_locked", [False, True], ids=["ordinary", "locked-folder"])
def test_returns_scores_and_only_the_right_marked_pages(packet, tmp_path, monkeypatch, folder_rename_locked):
    with pymupdf.open(packet) as doc:
        assert [p.get_label() for p in doc] == [str(i + 1) for i in range(len(doc))]
        assert len(doc) == 9  # one shared cover, six submission pages, two mark sheets
        cover = doc[0].get_text()
        assert "S001" in cover and "S002" in cover
        assert CURIE not in cover and EINSTEIN not in cover
        strip_height = doc[1].rect.height - 842 * A4_WIDTH_PT / 595
        assert strip_height == pytest.approx(21, abs=0.01)
        assert_compact_page_code(doc[1], strip_height)
    edited = tmp_path / "renamed.pdf"
    mark_copy(packet, edited)
    read = inspect_packet(edited)
    assert read.questions == QUESTIONS
    assert {s.sid: s.scores for s in read.students} == EXPECTED
    assert all(not any(s.issues) for s in read.students)
    target = tmp_path / "export"
    if folder_rename_locked:
        rename = os.rename

        def deny_folder_rename(source, destination):
            if destination == target:
                error = PermissionError("Access to the synced directory was denied")
                error.winerror = 5
                raise error
            return rename(source, destination)

        monkeypatch.setattr(os, "rename", deny_folder_rename)
    export_packet(edited, read, EXPECTED, target)
    with ZipFile(target / "Feedback.zip") as zipped, pymupdf.open(edited) as source:
        assert sorted(zipped.namelist()) == [
            f"{CURIE}/answer.pdf", f"{CURIE}/working.pdf", f"{EINSTEIN}/answer.pdf"
        ]
        for student in read.students:
            original_sheet = source[student.grade_page]
            for filename, file_pages in student.files.items():
                returned = target / "Feedback" / student.folder / filename
                assert zipped.read(f"{student.folder}/{filename}") == returned.read_bytes()
                with pymupdf.open(returned) as marked:
                    assert len(marked) == len(file_pages) + 1
                    sheet = marked[-1]
                    assert_feedback_marks(sheet, EXPECTED[student.sid], editable_source=original_sheet)
                    assert f"S{student.sid:03d}" in sheet.get_text()
                    other = 3 - student.sid
                    assert f"S{other:03d}" not in sheet.get_text()
                    text = unicodedata.normalize("NFKC", sheet.get_text())
                    for line in COMMENTS[student.sid].splitlines():
                        assert text.count(line) == 1
                    for line in COMMENTS[other].splitlines():
                        assert line not in text
                    assert all("Submission index" not in page.get_text() for page in marked)
                    notes = [a.info["content"] for a in sheet.annots() if a.type[1] == "Text"]
                    assert notes == [f"Feedback for student {student.sid}"]
    with pymupdf.open(target / "Feedback" / CURIE / "answer.pdf") as marked:
        assert "Student 01, answer.pdf, page 1" in marked[0].get_text()
        assert [a.type[1] for a in marked[0].annots()] == ["Highlight"]
    with ZipFile(target / "Marks.xlsx") as workbook:
        ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        sheet = ET.fromstring(workbook.read("xl/worksheets/sheet1.xml"))
        strings = ET.fromstring(workbook.read("xl/sharedStrings.xml")).findall("x:si/x:t", ns)
        for row, identity in enumerate([("First name", "Last name", "ID number"),
                                        ("Marie", "Curie", "00456"), ("Albert", "Einstein", "123")], start=1):
            for column, expected_text in zip("ABC", identity):
                cell = sheet.find(f".//x:c[@r='{column}{row}']", ns)
                assert cell.get("t") == "s"
                assert strings[int(cell.find("x:v", ns).text)].text == expected_text
        for row, (first, second, total) in enumerate([(0, 4.5, 4.5), (10, 5, 15)], start=2):
            for col, value in zip("DEF", [first, second, total]):
                cell = sheet.find(f".//x:c[@r='{col}{row}']/x:v", ns)
                assert float(cell.text) == value
            assert sheet.find(f".//x:c[@r='F{row}']/x:f", ns).text == f"SUM(D{row}:E{row})"


def _landmarks(page, scale=1, clip=None):
    """Locate the red annotation and green page content in rendered coordinates."""
    pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), clip=clip, alpha=False)
    red, green, _ = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).split()
    return ImageChops.subtract(red, green).getbbox(), ImageChops.subtract(green, red).getbbox()


def test_meld_fits_visible_pages_to_a4_width_and_keeps_annotations_aligned(tmp_path):
    folder = tmp_path / "submissions" / CURIE
    folder.mkdir(parents=True)
    original = folder / "work.pdf"
    with pymupdf.open() as doc:
        # Exercise upscaling, downscaling, an offset crop, rotations and PDF user units.
        for width, height, rotation, unit in [
            (180, 300, 0, 1), (1050, 640, 0, 1), (530, 800, 90, 1),
            (680, 460, 180, 2), (630, 370, 270, 1),
        ]:
            page = doc.new_page(width=width, height=height)
            page.set_cropbox(pymupdf.Rect(17, 29, width - 9, height - 11))
            width, height = page.rect.width, page.rect.height
            page.draw_rect((0.11 * width, 0.19 * height, 0.37 * width, 0.42 * height),
                           color=None, fill=(0, 1, 0))
            mark = page.add_rect_annot((0.51 * width, 0.58 * height, 0.74 * width, 0.87 * height))
            mark.set_colors(stroke=(1, 0, 0), fill=(1, 0, 0))
            mark.update()
            page.insert_text((width / 8, height / 2), "Mark here")
            page.set_rotation(rotation)
            doc.xref_set_key(page.xref, "UserUnit", str(unit))
        doc.save(original)

    packet = tmp_path / "packet.pdf"
    meld(folder.parent, QUESTIONS, packet)
    marked = tmp_path / "marked.pdf"
    with pymupdf.open(original) as source, pymupdf.open(packet) as doc:
        assert all(p.rect.width == pytest.approx(A4_WIDTH_PT, abs=0.01) for p in doc)
        for number, src in enumerate(source, start=1):
            page = doc[number]  # One index page precedes this submission.
            scale = A4_WIDTH_PT / src.rect.width
            assert page.rect.height == pytest.approx(src.rect.height * scale + 21, abs=0.01)
            body = pymupdf.Rect(0, 21, page.rect.width, page.rect.height)
            for before, after in zip(_landmarks(src, scale), _landmarks(page, clip=body)):
                assert before is not None
                assert after == pytest.approx(before, abs=1)
            page.add_underline_annot(page.search_for("Mark here", quads=True))
        doc.save(marked)

    read = inspect_packet(marked)
    target = tmp_path / "reviewed"
    export_packet(marked, read, {1: [2, 3]}, target)
    with pymupdf.open(marked) as doc, pymupdf.open(target / "Feedback" / CURIE / "work.pdf") as returned:
        assert len(returned) == 6
        for number in range(1, len(returned)):
            page = returned[number - 1]
            assert [a.type[1] for a in page.annots()] == ["Square", "Underline"]
            assert page.get_pixmap().samples == doc[number].get_pixmap().samples


def test_internal_link_uses_source_and_destination_page_scales(tmp_path):
    original = tmp_path / "essay.pdf"
    with pymupdf.open() as doc:
        doc.new_page(width=300, height=500)
        doc.new_page(width=900, height=600)
        doc[0].insert_link({"kind": pymupdf.LINK_GOTO, "from": pymupdf.Rect(39, 89, 125, 103),
                            "page": 1, "to": pymupdf.Point(510, 235)})
        doc.save(original)
    with pymupdf.open(original) as doc:
        link, = doc[0].get_links()
        expected_from = link["from"] * (A4_WIDTH_PT / doc[0].rect.width) + (0, 21, 0, 21)
        expected_to = link["to"] * (A4_WIDTH_PT / doc[1].rect.width) + (0, 21)

    packet = tmp_path / "packet.pdf"
    create_packet([(CURIE, [original])], QUESTIONS, packet)
    target = tmp_path / "reviewed"
    export_packet(packet, inspect_packet(packet), {1: [2, 3]}, target)
    for path, first in [(packet, 1), (target / "Feedback" / CURIE / original.name, 0)]:
        with pymupdf.open(path) as doc:
            link, = doc[first].get_links()
            assert link["kind"] == pymupdf.LINK_GOTO and link["page"] == first + 1
            assert tuple(link["from"]) == pytest.approx(tuple(expected_from), abs=0.02)
            assert tuple(link["to"]) == pytest.approx(tuple(expected_to), abs=0.02)


def test_compact_page_ids_round_trip_for_a_thousand_hundred_page_submissions():
    # A full encode/decode pass also proves no two of these page identities collide.
    batch = "0123456789abcdef"
    for student in range(1, 1001):
        for page in range(1, 101):
            file_number = 1 + (student + page) % 9
            encoded = compact_page_id(batch, student, file_number, page)
            assert read_compact_page_id(encoded.encode("ascii")) == [
                "MM1", batch, student, "page", file_number, page,
            ]
    for batch in ("0000000000000000", "ffffffffffffffff"):
        payload = compact_page_id(batch, 1000, 9, 100)
        assert payload.isascii() and payload.isalnum()
        assert read_compact_page_id(payload.encode("ascii")) == ["MM1", batch, 1000, "page", 9, 100]
    assert read_compact_page_id(b"unrelated barcode") is None
    assert read_compact_page_id(b"") is None


@pytest.mark.parametrize("dpi", [72, 73, 74, 75, 96, 144])
def test_compact_page_code_reads_at_requested_cohort_size_after_flattening(dpi):
    # Exercise the page at the capacity boundary without building 100,000 pages.
    batch = "0123456789abcdef"
    with pymupdf.open() as source, pymupdf.open() as flattened:
        page = source.new_page(width=A4_WIDTH_PT, height=842)
        _tag_page(source, 0, batch, 1000, 9, 100, 100, {page.xref: 1.0})
        tagged = source[0]
        assert "S1000" in tagged.get_text() and "Page 100/100" in tagged.get_text()
        assert_compact_page_code(tagged, 21)
        bitmap = tagged.get_pixmap(dpi=dpi)
        scanned = flattened.new_page(width=tagged.rect.width, height=tagged.rect.height)
        scanned.insert_image(scanned.rect, pixmap=bitmap)
        assert _page_label(scanned) == ["MM1", batch, 1000, "page", 9, 100]


def test_page_code_survives_fractional_pixel_alignment_on_a_tall_page():
    # This ID and page aspect ratio reproduce a 73-dpi save where scanning the
    # whole corner misses the code, but a crop around its quiet zone reads it.
    batch = "e405228fb5466a16"
    with pymupdf.open() as source, pymupdf.open() as flattened:
        page = source.new_page(width=A4_WIDTH_PT, height=936.6625)
        _tag_page(source, 0, batch, 492, 3, 94, 100, {page.xref: 1.0})
        tagged = source[0]
        bitmap = tagged.get_pixmap(dpi=73, colorspace=pymupdf.csGRAY)
        scanned = flattened.new_page(width=tagged.rect.width, height=tagged.rect.height)
        scanned.insert_image(scanned.rect, pixmap=bitmap)
        assert _page_label(scanned) == ["MM1", batch, 492, "page", 3, 94]


@pytest.mark.parametrize(("student", "page_number"), [(1001, 1), (1, 101)])
def test_page_codes_outside_the_compact_range_remain_readable(student, page_number):
    batch = "ffffffffffffffff"
    assert compact_page_id(batch, student, 9, page_number) is None
    with pymupdf.open() as source:
        page = source.new_page(width=A4_WIDTH_PT, height=842)
        _tag_page(source, 0, batch, student, 9, page_number, page_number, {page.xref: 1.0})
        assert _page_label(source[0]) == ["MM1", batch, student, "page", 9, page_number]


def test_nine_pdfs_round_trip_in_one_student_folder(tmp_path):
    inputs = tmp_path / "inputs"
    folder = inputs / CURIE
    folder.mkdir(parents=True)
    names = [f"Answer {number}.pdf" for number in range(1, 10)]
    for name in names:
        with pymupdf.open() as doc:
            doc.new_page().insert_text((50, 120), name)
            doc.save(folder / name)
    packet = tmp_path / "packet.pdf"
    meld(inputs, QUESTIONS, packet)
    reviewed = inspect_packet(packet)
    assert [list(student.files) for student in reviewed.students] == [names]
    results = tmp_path / "results"
    export_packet(packet, reviewed, {1: [10, 5]}, results)
    with ZipFile(results / "Feedback.zip") as archive:
        assert sorted(archive.namelist()) == [f"{CURIE}/{name}" for name in names]
    for name in names:
        with pymupdf.open(results / "Feedback" / CURIE / name) as returned:
            assert name in returned[0].get_text()
            assert "15 / 15" in returned[-1].get_text()

    shutil.copyfile(folder / names[-1], folder / "Answer 10.pdf")
    with pytest.raises(ValueError, match="1 to 9 PDFs"):
        meld(inputs, QUESTIONS, tmp_path / "too-many.pdf")


def test_raised_file_limit_preserves_a_submission_across_cover_pages(tmp_path):
    inputs = tmp_path / "inputs"
    names = [f"Answer {number:02}.pdf" for number in range(1, 46)]
    other_names = names[:15]
    for folder, filenames in ((CURIE, other_names), (EINSTEIN, names)):
        directory = inputs / folder
        directory.mkdir(parents=True)
        for name in filenames:
            with pymupdf.open() as source:
                source.new_page().insert_text((50, 120), f"{folder} / {name}")
                source.save(directory / name)
    packet = tmp_path / "marking.pdf"
    meld(inputs, [], packet, max_pdfs_per_student=len(names))
    reordered = tmp_path / "marked.pdf"
    incomplete = tmp_path / "missing-tail.pdf"
    with pymupdf.open(packet) as doc:
        covers = len(doc) - len(names) - len(other_names)
        assert covers >= 2
        first_einstein = covers + len(other_names)
        assert [(level, start - 1) for level, _, start in doc.get_toc()] == [
            (1, covers), (1, first_einstein)]
        linked_covers = [cover.number for cover in doc.pages(0, covers)
                         if any(link["page"] == first_einstein for link in cover.get_links())]
        assert len(linked_covers) >= 2
        first_tail_file = min(map(int, re.findall(r"^File (\d+)$", doc[covers - 1].get_text(), re.MULTILINE)))
        assert first_tail_file > 1
        doc[first_einstein + 9].add_text_annot((50, 180), "Remember the units")
        doc.select(list(reversed(range(len(doc)))))
        doc.save(reordered)
    with pymupdf.open(packet) as doc:
        # Losing the last index fragment and all its pages must still be detected.
        doc.select([*range(covers - 1), *range(covers, first_einstein + first_tail_file - 1)])
        assert len(doc) >= len(names)  # The declared file count still fits in the shortened PDF.
        doc.save(incomplete)

    with pytest.raises(ValueError):
        inspect_packet(incomplete)
    reviewed = inspect_packet(reordered)
    assert [(student.folder, list(student.files)) for student in reviewed.students] == [
        (CURIE, other_names), (EINSTEIN, names)]
    result = tmp_path / "results"
    export_packet(reordered, reviewed, {}, result)
    with ZipFile(result / "Feedback.zip") as archive:
        assert set(archive.namelist()) == ({f"{EINSTEIN}/{name}" for name in names}
                                          | {f"{CURIE}/{name}" for name in other_names})
    for name in names:
        with pymupdf.open(result / "Feedback" / EINSTEIN / name) as returned:
            assert f"{EINSTEIN} / {name}" in returned[0].get_text()
            if name == names[9]:
                page = returned[0]
                assert [a.info["content"] for a in page.annots()] == ["Remember the units"]


@pytest.mark.parametrize("dpi", [72, 96, 144])
def test_image_only_reordered_packet_requires_confirmation(packet, tmp_path, dpi):
    edited = tmp_path / "edited.pdf"
    flat = tmp_path / "flattened.pdf"
    mark_copy(packet, edited)
    with pymupdf.open(edited) as source, pymupdf.open() as raster:
        for page_num in reversed(range(len(source))):
            original = source[page_num]
            bitmap = original.get_pixmap(dpi=dpi, annots=True)
            new = raster.new_page(width=original.rect.width, height=original.rect.height)
            new.insert_image(new.rect, pixmap=bitmap)
        raster.save(flat, deflate=True)
    read = inspect_packet(flat)
    for student in read.students:
        assert all("flattened" in reason for reason in student.issues)
        assert student.scores == [None, None]
    with pytest.raises(ValueError):
        export_packet(flat, read, {1: [0, 4.5], 2: [10, None]}, tmp_path / "incomplete")
    assert not (tmp_path / "incomplete").exists()
    reviewed_marks = {1: [2.25, 4.5], 2: [10, 5]}
    export_packet(flat, read, reviewed_marks, tmp_path / "reviewed")
    original_student = inspect_packet(edited).students[0]
    first_page = original_student.files["answer.pdf"][0]
    with pymupdf.open(flat) as raster, pymupdf.open(tmp_path / "reviewed/Feedback" / CURIE / "answer.pdf") as restored:
        before = raster[len(raster) - 1 - first_page].get_pixmap(dpi=dpi)
        after = restored[0].get_pixmap(dpi=dpi)
        assert before.samples == after.samples
        assert len(restored) == 3
        assert_feedback_marks(restored[-1], reviewed_marks[1])
        # Image-only saves retain the visible comment even when none of its
        # text can be extracted. Check the feedback area at the physical page scale.
        with pymupdf.open(edited) as original:
            sheet = original[original_student.grade_page]
            comment_box, = (w.rect for w in sheet.widgets() if w.field_flags & pymupdf.PDF_TX_FIELD_IS_MULTILINE)
        original_flat = raster[len(raster) - 1 - original_student.grade_page]
        assert restored[-1].get_pixmap(clip=comment_box, dpi=dpi).samples == original_flat.get_pixmap(
            clip=comment_box, dpi=dpi).samples


def test_invalid_values_and_blanks_are_distinct_from_zero(packet, tmp_path):
    fresh = inspect_packet(packet)
    assert all("blank" in msg for s in fresh.students for msg in s.issues)
    edited = tmp_path / "above-limit.pdf"
    mark_copy(packet, edited, over_limit=True)
    read = inspect_packet(edited)
    assert read.students[0].scores == [None, 4.5]
    assert "outside" in read.students[0].issues[0]
    with pytest.raises(ValueError, match="1\\(a\\)"):
        export_packet(edited, read, {1: [11, 4.5], 2: [10, 5]}, tmp_path / "invalid")
    # Re-exporting from the same saved packet uses the newly confirmed scores each time.
    with pymupdf.open(edited) as original:
        original_sheet = original[read.students[0].grade_page]
        for marks in ([7.25, 4.5], [0.1, 0.2]):
            target = tmp_path / f"reviewed-{marks[0]}"
            reviewed = {**EXPECTED, 1: marks}
            export_packet(edited, read, reviewed, target)
            with pymupdf.open(target / "Feedback" / CURIE / "answer.pdf") as returned:
                assert len(returned) == 3
                assert_feedback_marks(returned[-1], reviewed[1], editable_source=original_sheet)
            with ZipFile(target / "Marks.xlsx") as workbook:
                ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                sheet = ET.fromstring(workbook.read("xl/worksheets/sheet1.xml"))
                assert float(sheet.find(".//x:c[@r='F2']/x:v", ns).text) == pytest.approx(sum(marks))
    assert inspect_packet(edited).students[0].scores == [None, 4.5]


def test_twelve_question_sheet_keeps_blank_and_overflow_feedback_with_the_right_student(tmp_path):
    answer = tmp_path / "answer.pdf"
    with pymupdf.open() as doc:
        doc.new_page()
        doc.save(answer)
    questions = [(f"Part {i}", 2) for i in range(1, 13)]
    packet = tmp_path / "packet.pdf"
    create_packet([(CURIE, [answer]), (EINSTEIN, [answer])], questions, packet)
    comments = [f"Line {i:02}. Compare x < y & check the units." for i in range(1, 31)]
    comments.append("End of café review. Check Δp.")
    edited = tmp_path / "marked.pdf"
    with pymupdf.open(packet) as doc:
        for student in inspect_packet(packet).students:
            sheet = doc[student.grade_page]
            fields = list(sheet.widgets())
            feedback, = (w for w in fields if w.field_flags & pymupdf.PDF_TX_FIELD_IS_MULTILINE)
            assert feedback.field_type == pymupdf.PDF_WIDGET_TYPE_TEXT
            assert sheet.rect.contains(feedback.rect)
            assert not feedback.field_value
            if student.sid == 2:
                # Some editors save the new value but leave an old appearance.
                doc.xref_set_key(feedback.xref, "V", pymupdf.get_pdf_str("\r\n".join(comments)))
            scores = [w for w in fields if w.field_name != feedback.field_name]
            assert len(scores) == 12
            score_bottom = max(w.rect.y1 for w in scores)
            assert feedback.rect.y0 > score_bottom
            for widget in scores:
                widget.field_value = "1"
                widget.update()
        doc.save(edited)

    reviewed = inspect_packet(edited)
    assert all(not any(student.issues) for student in reviewed.students)
    target = tmp_path / "export"
    export_packet(edited, reviewed, {s.sid: s.scores for s in reviewed.students}, target)
    for student in reviewed.students:
        with pymupdf.open(target / "Feedback" / student.folder / answer.name) as returned:
            sheet = returned[1]
            total, = sheet.search_for("Total")
            label, = sheet.search_for("Feedback", clip=pymupdf.Rect(0, score_bottom, sheet.rect.width, sheet.rect.height))
            assert score_bottom < total.y0 < total.y1 <= label.y0
            assert "12 / 24" in sheet.get_text()
            text = " ".join(page.get_text() for page in returned)
            if student.sid == 1:
                assert len(returned) == 2
                assert comments[0] not in text
            else:
                assert len(returned) > 2
                for line in comments:
                    assert text.count(line) == 1
                last = returned[-1]
                final_line, = last.search_for(comments[-1])
                assert last.rect.contains(final_line)
                assert min(last.get_pixmap(clip=final_line, colorspace=pymupdf.csGRAY).samples) < 128


@pytest.mark.parametrize("damage", ["missing", "duplicated", "mixed"])
def test_unsafe_page_assignment_stops_export(packet, tmp_path, damage):
    broken = tmp_path / "broken.pdf"
    with pymupdf.open(packet) as doc:
        if damage == "missing":
            doc.delete_page(2)
        elif damage == "duplicated":
            doc.copy_page(2)
        else:
            other_path = tmp_path / "other.pdf"
            meld(tmp_path / "submissions", QUESTIONS, other_path)
            with pymupdf.open(other_path) as other:
                # Same student, file and page numbers, but from a different meld.
                doc.delete_page(2)
                doc.insert_pdf(other, from_page=2, to_page=2, start_at=2)
        doc.save(broken)
    message = {"missing": "Missing page", "duplicated": "Duplicate page", "mixed": "different packet"}
    with pytest.raises(ValueError, match=message[damage]):
        inspect_packet(broken)


def test_changed_file_cancels_export(packet, tmp_path):
    read = inspect_packet(packet)
    with packet.open("ab") as file:
        file.write(b"\n")
    with pytest.raises(ValueError, match="changed"):
        export_packet(packet, read, EXPECTED, tmp_path / "stale")
    assert not (tmp_path / "stale").exists()


@pytest.mark.parametrize("during_export", [False, True], ids=["already-present", "created-while-exporting"])
def test_existing_feedback_folder_is_preserved(packet, tmp_path, monkeypatch, during_export):
    target = tmp_path / "previous feedback"
    old_zip = target / "Feedback.zip"

    def put_existing_feedback_in_place():
        target.mkdir()
        old_zip.write_bytes(b"original feedback")

    if during_export:
        write_workbook = workflow._write_workbook

        def publish_another_export(*args):
            write_workbook(*args)
            put_existing_feedback_in_place()

        monkeypatch.setattr(workflow, "_write_workbook", publish_another_export)
    else:
        put_existing_feedback_in_place()

    with pytest.raises(FileExistsError):
        export_packet(packet, inspect_packet(packet), EXPECTED, target)
    assert list(target.iterdir()) == [old_zip]
    assert old_zip.read_bytes() == b"original feedback"


@pytest.mark.parametrize(("folder", "identity"), [
    ("189 - O’Neill Jean Marie - Assignment", ("Jean Marie", "O’Neill", "189")),
    ("de Vries, Anne Marie_00031_assignsubmission_file", ("Anne Marie", "de Vries", "00031")),
    ("Participant 4_0091_assignsubmission_file", ("", "", "0091")),
    ("unrecognised folder", ("", "", "")),
])
def test_student_details(folder, identity):
    assert _student_details(folder) == identity


def test_large_cohort_cover_navigation_and_recovery(tmp_path):
    source = tmp_path / "Essay.pdf"
    appendix = tmp_path / "Appendix.pdf"
    with pymupdf.open() as doc:
        doc.new_page()
        doc.save(source)
        doc.new_page()
        doc.save(appendix)
    folders = [f"Surname Given_{sid:04d}_assignsubmission" for sid in range(1, 46)]
    packet = tmp_path / "cohort.pdf"
    submissions = [(folder, [source]) for folder in folders]
    submissions[0] = (folders[0], [source, appendix])
    create_packet(submissions, QUESTIONS, packet)
    students = inspect_packet(packet).students
    assert [s.folder for s in students] == folders
    first_pages = [s.files[source.name][0] for s in students]
    damaged = tmp_path / "missing-cover.pdf"
    with pymupdf.open(packet) as doc:
        covers = first_pages[0]
        assert 1 < covers < 5
        bookmarks = doc.get_toc()
        assert [(level, page - 1) for level, title, page in bookmarks] == [(1, p) for p in first_pages]
        for student, (_, title, _) in zip(students, bookmarks, strict=True):
            assert f"S{student.sid:03d}" in title

        # A click directly on each printed submission reference opens its first page.
        linked = []
        for cover in doc.pages(0, covers):
            links = cover.get_links()
            assert links and all(link["kind"] == pymupdf.LINK_GOTO for link in links)
            targets = set()
            for student, first_page in zip(students, first_pages, strict=True):
                for box in cover.search_for(f"S{student.sid:03d}"):
                    centre = (box.tl + box.br) / 2
                    assert [link["page"] for link in links if centre in link["from"]] == [first_page]
                    linked.append(student.sid)
                    targets.add(first_page)
            assert {link["page"] for link in links} == targets
        assert linked == [s.sid for s in students]
        doc.delete_page(covers - 1)
        doc.save(damaged)
    with pytest.raises(ValueError, match="Missing"):
        inspect_packet(damaged)


@pytest.mark.parametrize("another_file_arrives", [False, True], ids=["clean-retry", "keep-unrelated-file"])
def test_partial_export_copy_is_rolled_back(packet, tmp_path, monkeypatch, another_file_arrives):
    target = tmp_path / "reviewed"
    unrelated = target / "my notes.txt"
    copyfileobj = shutil.copyfileobj
    copies = []

    def interrupt_copy(source, destination, *args, **kwargs):
        name = getattr(destination, "name", None)
        if isinstance(name, (str, Path)) and Path(name).is_relative_to(target):
            copies.append(Path(name))
            if len(copies) == 2:
                if another_file_arrives:
                    unrelated.write_text("Keep me")
                destination.write(b"partial result")
                raise OSError("Out of disk space")
        return copyfileobj(source, destination, *args, **kwargs)

    monkeypatch.setattr(shutil, "copyfileobj", interrupt_copy)
    with pytest.raises(OSError, match="Out of disk space"):
        export_packet(packet, inspect_packet(packet), EXPECTED, target)
    assert len(copies) == 2
    if another_file_arrives:
        assert list(target.rglob("*")) == [unrelated]
        assert unrelated.read_text() == "Keep me"
    else:
        assert not target.exists()
