"""Annotation-only packets can be returned using just their printed index."""

from zipfile import ZipFile

import pymupdf
import pytest

from moodlemeld.workflow import export_packet, inspect_packet, meld


@pytest.fixture
def submissions(tmp_path):
    source = tmp_path / "submissions"
    files = {
        "Curie Marie_00456_assignsubmission/answer.pdf": ["Curie answer 1", "Curie answer 2"],
        "Curie Marie_00456_assignsubmission/rough notes.pdf": ["Curie notes"],
        "Einstein Albert_123_assignsubmission/answer.pdf": ["Einstein answer"],
    }
    for name, texts in files.items():
        path = source / name
        path.parent.mkdir(parents=True, exist_ok=True)
        with pymupdf.open() as pdf:
            for text in texts:
                page = pdf.new_page()
                page.insert_text((40, 150), text)
                page.add_text_annot((40, 180), f"Original note on {text}")
                if text == "Curie notes":
                    page.set_rotation(90)
            pdf.save(path)
    return source, files


@pytest.mark.parametrize(("initials", "zip_feedback"), [("", False), ("MKXZ", True)])
def test_annotation_only_returns_each_annotated_file(submissions, tmp_path, initials, zip_feedback):
    source, files = submissions
    marking = tmp_path / "marking.pdf"
    meld(source, [], marking)
    marked = tmp_path / "reordered and marked.pdf"
    with pymupdf.open(marking) as pdf:
        assert len(pdf) == 5  # One index followed by four submitted pages.
        assert [page for _, _, page in pdf.get_toc()] == [2, 5]
        assert [link["page"] for link in pdf[0].get_links()] == [1, 4]
        assert "Annotation-only marking" in pdf[0].get_text().splitlines()
        for page in pdf.pages(1):
            assert not list(page.widgets())
            text = next(line for line in page.get_text().splitlines() if line.startswith(("Curie", "Einstein")))
            page.add_text_annot((180, 200), f"Marker comment on {text}")
        pdf.select([4, 2, 0, 3, 1])  # Move the index and separate both pages of the first answer.
        pdf.set_metadata({})
        pdf.set_toc([])
        pdf.save(marked)

    packet = inspect_packet(marked)
    assert packet.questions == []
    assert all(s.grade_page is None and s.scores == [] and s.issues == [] for s in packet.students)
    output = tmp_path / "returned"
    export_packet(marked, packet, {}, output, marker_initials=initials, zip_feedback=zip_feedback)
    assert not (output / "Marks.xlsx").exists()
    assert (output / "Feedback.zip").exists() == zip_feedback
    feedback = output / "Feedback"
    assert {p.relative_to(feedback).as_posix() for p in feedback.rglob("*.pdf")} == set(files)
    for name, texts in files.items():
        with pymupdf.open(feedback / name) as pdf:
            assert len(pdf) == len(texts)
            for number, (page, text) in enumerate(zip(pdf, texts, strict=True)):
                assert text in page.get_text()
                assert ("MKXZ" in page.get_text()) == (bool(initials) and number == 0)
                notes = {note.info["content"] for note in page.annots()}
                assert notes == {f"Original note on {text}", f"Marker comment on {text}"}
    if zip_feedback:
        with ZipFile(output / "Feedback.zip") as archive:
            assert set(archive.namelist()) == set(files)
            for name in files:
                assert archive.read(name) == (feedback / name).read_bytes()


@pytest.mark.parametrize(("questions", "missing"), [([], "Missing page"), ([("Q1", 3)], "Missing marking sheet")])
def test_packet_mode_does_not_mask_a_missing_page(submissions, tmp_path, questions, missing):
    source, _ = submissions
    marking = tmp_path / "marking.pdf"
    damaged = tmp_path / "damaged.pdf"
    meld(source, questions, marking)
    with pymupdf.open(marking) as pdf:
        if questions:
            # Even if every grading sheet is removed, the index still requires scores.
            pdf.delete_pages([page.number for page in pdf if list(page.widgets())])
        else:
            pdf.delete_page(1)
        pdf.save(damaged)
    with pytest.raises(ValueError, match=missing):
        inspect_packet(damaged)
