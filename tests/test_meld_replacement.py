from pathlib import Path
from zipfile import ZipFile

import pymupdf
import pytest

from moodlemeld import workflow


@pytest.fixture
def submissions(tmp_path):
    root = tmp_path / "submissions"
    student = root / "Curie Marie_456_assignsubmission"
    student.mkdir(parents=True)
    with pymupdf.open() as pdf:
        pdf.new_page().insert_text((40, 40), "Original answer")
        pdf.save(student / "answer.pdf")
    return root


@pytest.mark.parametrize("use_wrapper", [False, True])
def test_confirmed_replacement_beside_student_folders(submissions, use_wrapper):
    source = submissions.parent if use_wrapper else submissions
    output = submissions / "marking.pdf"
    workflow.meld(source, [], output)
    with pytest.raises(FileExistsError):
        workflow.meld(source, [("Q", 4)], output)
    workflow.meld(source, [("Q", 4)], output, replace_existing=output.stat())
    packet = workflow.inspect_packet(output)
    assert packet.questions == [("Q", 4)]
    assert list(packet.students[0].files) == ["answer.pdf"]


def test_failed_build_preserves_original(tmp_path, submissions, monkeypatch):
    output = tmp_path / "marking.pdf"
    output.write_bytes(b"previous marking PDF")

    def fail(subs, questions, staged, **kwargs):
        staged.write_bytes(b"incomplete")
        raise ValueError("Cannot finish the packet")

    monkeypatch.setattr(workflow, "create_packet", fail)
    with pytest.raises(ValueError, match="Cannot finish"):
        workflow.meld(submissions, [], output, replace_existing=output.stat())
    assert output.read_bytes() == b"previous marking PDF"


@pytest.mark.parametrize("confirmed", [True, False])
def test_preserves_file_written_during_build(tmp_path, submissions, monkeypatch, confirmed):
    output = tmp_path / "marking.pdf"
    snapshot = None
    if confirmed:
        output.write_bytes(b"first version")
        snapshot = output.stat()

    def concurrent_write(subs, questions, staged, **kwargs):
        staged.write_bytes(b"new packet")
        output.write_bytes(b"saved by another marker")

    monkeypatch.setattr(workflow, "create_packet", concurrent_write)
    with pytest.raises(FileExistsError):
        workflow.meld(submissions, [], output, replace_existing=snapshot)
    assert output.read_bytes() == b"saved by another marker"


def test_refuses_to_replace_input_file_or_zip(tmp_path, submissions):
    answer, = submissions.rglob("*.pdf")
    archive = tmp_path / "submissions.zip"
    with ZipFile(archive, "w") as zipped:
        zipped.write(answer, answer.relative_to(submissions))
    for source, output in ((submissions, answer), (archive, archive)):
        original = output.read_bytes()
        with pytest.raises(ValueError, match="separate"):
            workflow.meld(source, [], output, replace_existing=output.stat())
        assert output.read_bytes() == original


def test_confirming_an_alias_does_not_replace_a_student_pdf(tmp_path, submissions):
    answer, = submissions.rglob("*.pdf")
    alias = tmp_path / "other name.pdf"
    try:
        alias.hardlink_to(answer)
    except OSError:
        pytest.skip("This filesystem does not provide hard links")
    with pytest.raises(ValueError, match="original student PDFs"):
        workflow.meld(submissions, [], alias, replace_existing=alias.stat())
    assert alias.samefile(answer)


def test_locked_output_survives_failed_replacement(tmp_path, submissions, monkeypatch):
    output = tmp_path / "marking.pdf"
    output.write_bytes(b"old packet")
    replace = Path.replace

    def deny_replace(staged, target):
        if target == output:
            raise PermissionError("in use")
        return replace(staged, target)

    monkeypatch.setattr(Path, "replace", deny_replace)
    with pytest.raises(PermissionError, match="Could not replace"):
        workflow.meld(submissions, [], output, replace_existing=output.stat())
    assert output.read_bytes() == b"old packet"
