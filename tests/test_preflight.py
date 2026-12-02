from zipfile import ZipFile

import pymupdf
import pytest

from moodlemeld.workflow import meld, scan_submissions


def pdf_bytes():
    with pymupdf.open() as pdf:
        pdf.new_page().insert_text((30, 30), "An answer")
        return pdf.tobytes()


@pytest.mark.parametrize("as_zip", [False, True])
def test_warnings_reflect_student_folders_in_wrapped_download(tmp_path, as_zip):
    entries = {
        "Assignment/Curie Marie_456_assignsubmission/answer.pdf": pdf_bytes(),
        "Assignment/Curie Marie_456_assignsubmission/diagram.jpg": b"image",
        "Assignment/Other student/paper.PDF": pdf_bytes(),
        "Assignment/123_assignsubmission/paper.pdf": pdf_bytes(),
        "Assignment/No submission/": None,
        "Assignment/Only metadata/.DS_Store": b"",
        "Assignment/Only documents/report.docx": b"word",
        "Assignment/Only documents/Thumbs.db": b"",
        "Assignment/Other student/desktop.ini": b"",
        "Assignment/assignment notes.txt": b"notes",
        "__MACOSX/Assignment/ghost/._ghost.pdf": b"",
    }
    if as_zip:
        source = tmp_path / "assignment.zip"
        with ZipFile(source, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data or b"")
    else:
        source = tmp_path / "download"
        for name, data in entries.items():
            path = source / name
            if data is None:
                path.mkdir(parents=True)
            else:
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(data)
    plan = scan_submissions(source)
    assert (plan.included_count, plan.total_count) == (3, 6)
    assert plan.skipped_folders == ("No submission", "Only documents", "Only metadata")
    assert plan.omitted_files == ("Curie Marie_456_assignsubmission/diagram.jpg", "Only documents/report.docx")
    assert plan.unknown_folders == ("Other student",)
    assert any("Other student" in line and "ID" in line for line in plan.details)
    output = tmp_path / "marking.pdf"
    meld(source, [], output, plan=plan)
    with pymupdf.open(output) as packet:
        assert len(packet.get_toc()) == plan.included_count


def test_all_empty_or_non_pdf_folders_can_be_reported(tmp_path):
    archive = tmp_path / "empty.zip"
    with ZipFile(archive, "w") as z:
        z.writestr("wrapper/123_assignsubmission/", b"")
        z.writestr("wrapper/456_assignsubmission/notes:rough.docx", b"")
    plan = scan_submissions(archive)
    assert (plan.included_count, plan.total_count) == (0, 2)
    assert plan.skipped_folders == ("123_assignsubmission", "456_assignsubmission")
    assert plan.omitted_files == ("456_assignsubmission/notes:rough.docx",)
    target = tmp_path / "packet.pdf"
    with pytest.raises(ValueError, match="No PDF"):
        meld(archive, [], target, plan=plan)
    assert not target.exists()


def test_review_does_not_silently_discard_new_file(tmp_path):
    student = tmp_path / "assignment" / "123_assignsubmission"
    student.mkdir(parents=True)
    (student / "work.pdf").write_bytes(pdf_bytes())
    plan = scan_submissions(student.parent)
    (student / "diagram.png").touch()
    output = tmp_path / "marking.pdf"
    with pytest.raises(ValueError, match="changed after review"):
        meld(student.parent, [], output, plan=plan)
    assert not output.exists()


def test_lower_file_limit_applies_per_student_at_scan_and_meld(tmp_path):
    archive = tmp_path / "class.zip"
    folder = "Curie Marie_456_assignsubmission"
    work = pdf_bytes()
    with ZipFile(archive, "w") as zipped:
        zipped.writestr(f"{folder}/answer.pdf", work)
        zipped.writestr(f"{folder}/appendix.PDF", work)
        zipped.writestr(f"{folder}/notes.txt", b"Read me")
        zipped.writestr("Einstein Albert_123_assignsubmission/work.pdf", work)
    plan = scan_submissions(archive, max_pdfs_per_student=2)
    assert plan.included_count == 2
    with pytest.raises(ValueError, match=folder):
        scan_submissions(archive, max_pdfs_per_student=1)
    output = tmp_path / "marking.pdf"
    with pytest.raises(ValueError, match=folder):
        meld(archive, [], output, plan=plan, max_pdfs_per_student=1)
    assert not output.exists()


@pytest.mark.parametrize(("first", "second"), [
    ("Curie Marie_123_assignsubmission", "Einstein Albert_456_assignsubmission"),
    ("Unknown A", "Unknown B"),
])
def test_nested_pdf_not_mistaken_for_student_folder(tmp_path, first, second):
    archive = tmp_path / "class.zip"
    with ZipFile(archive, "w") as z:
        z.writestr(f"Class/{first}/attachments/work.pdf", pdf_bytes())
        z.writestr(f"Class/{second}/work.docx", b"")
    with pytest.raises(ValueError, match="directly inside"):
        scan_submissions(archive)
