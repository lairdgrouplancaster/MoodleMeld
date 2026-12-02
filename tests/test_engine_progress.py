"""Progress tracks actual pages and submissions in both marking modes."""

import pymupdf
import pytest

from prototype.packet import create_packet
from prototype.unpack import export_pdfs, inspect_packet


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
    assert [event for event in updates if event[1] is not None] == [
        ("Adding submission 1 of 2", 1, 2), ("Adding submission 2 of 2", 2, 2)]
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
    with pytest.raises(ValueError, match=rf"file 1 of S001 on PDF pages 2 and {pages + 1}"):
        inspect_packet(damaged)
