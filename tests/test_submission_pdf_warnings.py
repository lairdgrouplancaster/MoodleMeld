import os
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

import pymupdf
import pytest

from moodlemeld.preferences import WarningThresholds
from moodlemeld.submissions import inspect_submission_pdfs, scan_submissions
from moodlemeld.workflow import meld


FOLDER = "Curie Marie_456_assignsubmission"
MIB = 1024 ** 2


def annotated_pdf(first_count, size):
    with pymupdf.open() as doc:
        first = doc.new_page()
        first.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(1, 1, 12, 12), "uri": "https://example.org"})
        widget = pymupdf.Widget()
        widget.field_name = "field"
        widget.field_type = pymupdf.PDF_WIDGET_TYPE_TEXT
        widget.rect = pymupdf.Rect(15, 15, 35, 35)
        first.add_widget(widget)
        for i in range(first_count - 2):
            first.add_rect_annot((40 + i, 40, 50 + i, 50))
        second = doc.new_page()
        for i in range(10):
            second.add_rect_annot((i, 1, i + 10, 11))
        data = doc.tobytes()
    # A compressible PDF comment brings each file to an exact byte boundary
    # without moving any object or its cross-reference table.
    offset = data.rindex(b"startxref")
    return data[:offset] + b"%" + b"x" * (size - len(data) - 2) + b"\n" + data[offset:]


def write_input(tmp_path, as_zip, contents, compression=ZIP_DEFLATED):
    if as_zip:
        source = tmp_path / "download.zip"
        with ZipFile(source, "w", compression) as archive:
            for name, data in contents.items():
                archive.writestr(f"Assignment/{FOLDER}/{name}", data)
    else:
        source = tmp_path / "download"
        folder = source / "Assignment" / FOLDER
        folder.mkdir(parents=True, exist_ok=True)
        for name, data in contents.items():
            (folder / name).write_bytes(data)
    return source


@pytest.mark.parametrize("as_zip", [False, True])
def test_only_strictly_over_threshold_pdfs_warn(tmp_path, as_zip):
    source = write_input(tmp_path, as_zip, {
        "both.pdf": annotated_pdf(6, MIB + 1),
        "equal.pdf": annotated_pdf(5, MIB),
        "large.pdf": annotated_pdf(5, MIB + 1),
        "many.pdf": annotated_pdf(6, MIB),
    })
    events = []
    warnings = inspect_submission_pdfs(scan_submissions(source), WarningThresholds(1, 5),
                                       progress=lambda *event: events.append(event))
    assert [line.split(" — ")[0] for line in warnings] == [
        f"{FOLDER}/both.pdf", f"{FOLDER}/large.pdf", f"{FOLDER}/many.pdf"]
    assert all("1,048,577 bytes" in line and "1 MiB" in line for line in warnings[:2])
    assert all("6 annotations" in line and "Page 1" in line for line in (warnings[0], warnings[2]))
    assert "annotations" not in warnings[1] and "bytes" not in warnings[2]
    assert events[0] == (f"Checking {FOLDER}/both.pdf", 1, 4)
    assert events[-1] == (f"Checking {FOLDER}/many.pdf", 4, 4)


@pytest.mark.parametrize("as_zip", [False, True])
def test_unreadable_pdf_identifies_original_folder_and_file(tmp_path, as_zip):
    source = write_input(tmp_path, as_zip, {"bad.pdf": b"Not a PDF."})
    with pytest.raises(ValueError, match=rf"{FOLDER}/bad\.pdf"):
        inspect_submission_pdfs(scan_submissions(source), WarningThresholds())


def test_zip_member_read_error_identifies_file_in_preflight_and_meld(tmp_path):
    data = b"%PDF-1.7 unique deliberately damaged payload"
    source = write_input(tmp_path, True, {"bad.pdf": data}, ZIP_STORED)
    plan = scan_submissions(source)
    contents = source.read_bytes()
    source.write_bytes(contents.replace(data, b"!" + data[1:]))
    with pytest.raises(ValueError, match=rf"{FOLDER}/bad\.pdf.*CRC"):
        inspect_submission_pdfs(plan, WarningThresholds())
    events = []
    with pytest.raises(ValueError, match=rf"{FOLDER}/bad\.pdf.*CRC"):
        meld(source, [], tmp_path / "marking.pdf", plan=plan, progress=lambda *event: events.append(event))
    assert (f"Extracting {FOLDER}/bad.pdf", 1, 1) in events
    assert not (tmp_path / "marking.pdf").exists()


@pytest.mark.parametrize("as_zip", [False, True])
def test_same_named_same_length_change_requires_review(tmp_path, as_zip):
    data = annotated_pdf(5, 16384)
    source = write_input(tmp_path, as_zip, {"work.pdf": data})
    plan = scan_submissions(source)
    if not as_zip:
        original_time = (source / "Assignment" / FOLDER / "work.pdf").stat().st_mtime_ns
    write_input(tmp_path, as_zip, {"work.pdf": data.replace(b"%xxx", b"%yyy", 1)})
    if not as_zip:
        new_time = original_time + 10 ** 9
        os.utime(source / "Assignment" / FOLDER / "work.pdf", ns=(new_time, new_time))
    with pytest.raises(ValueError, match="changed after review"):
        meld(source, [], tmp_path / "marking.pdf", plan=plan)
    assert not (tmp_path / "marking.pdf").exists()
