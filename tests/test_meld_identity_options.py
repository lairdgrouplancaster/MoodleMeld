import pymupdf
import pytest

from moodlemeld.packet import A4_WIDTH, HEADER_HEIGHT
from moodlemeld.workflow import inspect_packet, meld


@pytest.mark.parametrize("names", [False, True])
@pytest.mark.parametrize("numbers", [False, True])
def test_visible_moodle_identities_and_recovery(tmp_path, names, numbers):
    root = tmp_path / "submissions"
    filename = "Curie Marie 00456 thesis.pdf"
    folder = root / "Curie Marie_00456_assignsubmission"
    folder.mkdir(parents=True)
    with pymupdf.open() as submitted:
        submitted.new_page().insert_text((100, 200), "Work as submitted")
        submitted.new_page().set_rotation(90)
        submitted.save(folder / filename)

    packet = tmp_path / "marking.pdf"
    meld(root, [("Q1", 10)], packet, show_student_names=names, show_student_numbers=numbers)
    with pymupdf.open(packet) as doc:
        assert len(doc) == 4
        (_, bookmark, _), = doc.get_toc()
        if not names:
            assert "Curie" not in bookmark and "Marie" not in bookmark
        if not numbers:
            assert "00456" not in bookmark
        for page in doc:
            text = page.get_text()
            assert ("Marie Curie" in text) == names
            assert ("ID 00456" in text) == numbers
            if not names:
                assert "Curie" not in text and "Marie" not in text
            if not numbers:
                assert "00456" not in text
        assert (filename in doc[0].get_text()) == (names and numbers)
        assert "Work as submitted" in doc[1].get_text()
        for page in (doc[1], doc[2]):
            if names or numbers:
                token = "Marie" if names else "00456"
                bounds, = page.search_for(token)
                drawn = bounds * page.rotation_matrix
                assert 0 <= drawn.y0 < drawn.y1 <= HEADER_HEIGHT
                assert 0 < drawn.x0 < drawn.x1 < A4_WIDTH - 50
    read = inspect_packet(packet)
    student, = read.students
    assert student.folder == folder.name
    assert student.files == {filename: [1, 2]}


def test_each_student_gets_their_own_unicode_label(tmp_path):
    root = tmp_path / "submissions"
    folder = root / "李 佳_00012_assignsubmission"
    other = root / "Ribas María_00345_assignsubmission"
    folder.mkdir(parents=True)
    other.mkdir()
    with pymupdf.open() as submitted:
        submitted.new_page()
        submitted.save(folder / "work.pdf")
        submitted.save(other / "work.pdf")
    packet = tmp_path / "marking.pdf"
    meld(root, [("Q1", 10)], packet, show_student_names=True)
    students = inspect_packet(packet).students
    assert {s.folder for s in students} == {folder.name, other.name}
    with pymupdf.open(packet) as doc:
        for page in doc:
            assert "00012" not in page.get_text() and "00345" not in page.get_text()
        for student in students:
            for index in [*student.files["work.pdf"], student.grade_page]:
                text = doc[index].get_text()
                assert ("佳" in text and "李" in text) == (student.folder == folder.name)
                assert ("María Ribas" in text) == (student.folder == other.name)
