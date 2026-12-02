from zipfile import ZipFile

import pymupdf
import pytest

from moodlemeld import workflow


@pytest.mark.parametrize("zip_feedback", [False, True])
@pytest.mark.parametrize("initials", ["", " É.L. "])
def test_unmeld_options_apply_to_every_returned_pdf(tmp_path, monkeypatch, initials, zip_feedback):
    submissions = tmp_path / "submissions"
    folder = submissions / "Curie Marie_456_assignsubmission"
    folder.mkdir(parents=True)
    for filename in ("answer.pdf", "working.pdf"):
        with pymupdf.open() as document:
            document.new_page().insert_text((40, 50), filename)
            document.save(folder / filename)

    packet_pdf = tmp_path / "marking.pdf"
    workflow.meld(submissions, [("Q1", 5)], packet_pdf)
    packet = workflow.inspect_packet(packet_pdf)
    out = tmp_path / "output"
    if not zip_feedback:
        # Large classes should not pay the cost of creating a discarded ZIP.
        monkeypatch.setattr(workflow, "ZipFile", lambda *a, **kw: pytest.fail("unexpected ZIP creation"))
    workflow.export_packet(packet_pdf, packet, {1: [4]}, out,
                           marker_initials=initials, zip_feedback=zip_feedback)

    assert (out / "Marks.xlsx").is_file()
    assert (out / "Feedback.zip").exists() == zip_feedback
    for filename in ("answer.pdf", "working.pdf"):
        path = out / "Feedback" / folder.name / filename
        with pymupdf.open(path) as pdf:
            assert filename in pdf[0].get_text()
            assert "Marked by" not in pdf[0].get_text()
            sheet = pdf[1]
            assert "4 / 5" in sheet.get_text()
            if initials:
                marker, = sheet.search_for("Marked by É.L.")
                total, = sheet.search_for("Total")
                assert sheet.rect.contains(marker) and marker.x0 > total.x1
                assert total.y0 <= (marker.y0 + marker.y1) / 2 <= total.y1
            else:
                assert "Marked by" not in sheet.get_text()
        if zip_feedback:
            with ZipFile(out / "Feedback.zip") as archive:
                assert archive.read(f"{folder.name}/{filename}") == path.read_bytes()
