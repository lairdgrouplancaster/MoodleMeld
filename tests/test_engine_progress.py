"""Progress tracks actual pages and submissions in both marking modes."""

import pymupdf
import pytest

from moodlemeld import packet as packet_builder
from moodlemeld import unpack
from moodlemeld.packet import create_packet
from moodlemeld.unpack import export_pdfs, inspect_packet


@pytest.mark.parametrize("questions", [[], [("Q1", 3)]])
def test_engine_reports_pages_submissions_and_final_write(tmp_path, questions):
    source = tmp_path / "essay.pdf"
    with pymupdf.open() as doc:
        for _ in range(2):
            doc.new_page()
        doc.save(source)
    students = [(name, [source]) for name in ("Curie Marie_12", "Einstein Albert_34")]
    updates = []

    def progress(message, current, total):
        updates.append((message, current, total))

    packet_path = tmp_path / "marking.pdf"
    create_packet(students, questions, packet_path, progress=progress)
    assert [event for event in updates if event[0].startswith("Adding submission")] == [
        ("Adding submission 1 of 2", 1, 2), ("Adding submission 2 of 2", 2, 2)]
    for folder, _ in students:
        label = f"{folder}/{source.name}"
        file_updates = [event for event in updates if label in event[0]]
        assert file_updates[:2] == [(f"Opening {label}", None, None), (f"Importing {label}", None, None)]
        assert file_updates[2:] == [
            (f"{action} — {label}, page {page} of 2", page, 2)
            for action in ("Copying links", "Reading page sizes", "Adding page headers")
            for page in (1, 2)
        ]
    assert updates[-1] == ("Writing the marking PDF…", None, None)
    updates.clear()
    read = inspect_packet(packet_path, progress=progress)
    pages = 1 + 4 + (2 if questions else 0)
    assert [event for event in updates if event[1] is not None] == [
        (f"Checking page {i} of {pages}", i, pages) for i in range(1, pages + 1)]
    updates.clear()
    scores = {1: [1], 2: [3]} if questions else {}
    export_pdfs(read, tmp_path / "returned", scores, progress=progress)
    assert updates == [("Saving feedback for submission 1 of 2", 1, 2),
                       ("Saving feedback for submission 2 of 2", 2, 2)]

    damaged = tmp_path / "duplicate.pdf"
    with pymupdf.open(packet_path) as doc:
        doc.copy_page(1)
        doc.save(damaged)
    with pytest.raises(ValueError, match=rf"file 1 of S001 on PDF pages 2 and {pages + 1}.*Curie Marie_12/essay\.pdf"):
        inspect_packet(damaged)


def test_bad_file_names_the_original_folder_even_with_duplicate_filenames(tmp_path):
    inputs = []
    for folder in ("Curie Marie_12", "Einstein Albert_34"):
        path = tmp_path / folder / "answer.pdf"
        path.parent.mkdir()
        with pymupdf.open() as doc:
            doc.new_page()
            doc.save(path)
        inputs.append((folder, [path]))
    path.write_bytes(b"damaged PDF")
    output = tmp_path / "packet.pdf"
    with pytest.raises(ValueError, match=r"Could not process Einstein Albert_34/answer\.pdf\."):
        create_packet(inputs, [], output)
    assert not output.exists()


def test_page_failure_reports_the_local_page_and_preserves_the_existing_packet(tmp_path, monkeypatch):
    original = tmp_path / "essay.pdf"
    with pymupdf.open() as doc:
        doc.new_page()
        doc.new_page()
        doc.save(original)
    tag = packet_builder._tag_page

    def fail_on_second_page(packet, index, batch, sid, file_number, page_number, *rest):
        if sid == 2 and page_number == 2:
            raise RuntimeError("Unreadable page content")
        return tag(packet, index, batch, sid, file_number, page_number, *rest)

    monkeypatch.setattr(packet_builder, "_tag_page", fail_on_second_page)
    output = tmp_path / "packet.pdf"
    output.write_bytes(b"prior marking PDF")
    updates = []
    students = [(name, [original]) for name in ("Curie Marie_12", "Einstein Albert_34")]
    with pytest.raises(ValueError, match=r"Einstein Albert_34/essay\.pdf, page 2 of 2\.\nUnreadable page content"):
        create_packet(students, [], output, progress=lambda *event: updates.append(event))
    assert updates[-1] == ("Adding page headers — Einstein Albert_34/essay.pdf, page 2 of 2", 2, 2)
    assert output.read_bytes() == b"prior marking PDF"


def test_returned_pdf_failure_names_its_source_student_and_filename(tmp_path, monkeypatch):
    source = tmp_path / "essay.pdf"
    with pymupdf.open() as doc:
        doc.new_page()
        doc.save(source)
    packet_path = tmp_path / "packet.pdf"
    create_packet([("Curie Marie_12", [source])], [], packet_path)

    def fail(*args):
        raise RuntimeError("Cannot copy page contents")

    monkeypatch.setattr(unpack, "_write_submission", fail)
    with pytest.raises(ValueError, match=r"Curie Marie_12/essay\.pdf\.\nCannot copy page contents"):
        export_pdfs(inspect_packet(packet_path), tmp_path / "returned", {})
