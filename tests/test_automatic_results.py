from concurrent.futures import ThreadPoolExecutor
from unittest.mock import Mock
from zipfile import ZipFile

import pymupdf
import pytest

from moodlemeld.results import save_result


def test_retries_and_concurrent_saves_preserve_completed_results(tmp_path):
    def save(value):
        return save_result(tmp_path, "Class marking.pdf", lambda path: path.write_bytes(value))

    with ThreadPoolExecutor(max_workers=2) as pool:
        first, second = pool.map(save, [b"first", b"second"])
    assert first != second
    assert (first.read_bytes(), second.read_bytes()) == (b"first", b"second")

    def fail(path):
        path.write_text("incomplete")
        raise ValueError("Cannot finish")

    with pytest.raises(ValueError, match="Cannot finish"):
        save_result(tmp_path, "Class marking.pdf", fail)
    assert {first.parent, second.parent} == set(tmp_path.iterdir())
    assert (first.read_bytes(), second.read_bytes()) == (b"first", b"second")


@pytest.fixture
def submissions_zip(tmp_path):
    archive = tmp_path / "Assignment 1.zip"
    with pymupdf.open() as doc, ZipFile(archive, "w") as zipped:
        doc.new_page().insert_text((20, 40), "An answer")
        zipped.writestr("Curie Marie_456_assignsubmission/answer.pdf", doc.tobytes())
    return archive


@pytest.fixture
def open_window(tmp_path, monkeypatch):
    tk = pytest.importorskip("tkinter")
    from moodlemeld import app as ui

    monkeypatch.setattr(ui, "results_root", lambda: tmp_path / "private results")
    for dialog in ("asksaveasfilename", "askdirectory", "askopenfilename"):
        monkeypatch.setattr(ui.filedialog, dialog, lambda **kw: pytest.fail("Unexpected file dialog"))

    def create():
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            pytest.skip(f"Tk display unavailable: {exc}")
        root.withdraw()
        app = ui.App(root, drops_enabled=False)
        monkeypatch.setattr(app, "run", lambda status, task, done: done(task(None)))
        monkeypatch.setattr(app, "confirm_original_pdf", lambda: pytest.fail("Unexpected original PDF warning"))
        return app

    return create


def test_meld_unmeld_and_reopen_without_a_destination_prompt(open_window, submissions_zip, monkeypatch):
    app = open_window()
    confirm = Mock(return_value="continue")
    monkeypatch.setattr(app, "confirm_original_pdf", confirm)
    try:
        app.select(submissions_zip, True)
        for _, _, remove in list(app.questions):
            remove.invoke()
        app.start_meld()
        marking = app.meld_result.path
        assert marking == app.pdf and marking.is_file() and marking.name == "Assignment 1 marking.pdf"
        assert app.unmeld_result.path is None and app.unmeld_result.instate(["disabled"])
        app.start_unmeld()
        feedback = app.unmeld_result.path
        assert (feedback / "Feedback.zip").is_file()
        app.start_meld()
        assert app.pdf != marking and marking.is_file()
        assert app.unmeld_result.path is None and app.unmeld_button.instate(["!disabled"])
        latest_pdf = app.pdf
        app.start_unmeld()
        assert confirm.call_count == 2
        assert app.unmeld_result.path != feedback and (feedback / "Feedback.zip").is_file()
        latest_feedback = app.unmeld_result.path
    finally:
        app.close()
    reopened = open_window()
    try:
        assert latest_pdf.is_file() and latest_feedback.is_dir()
        assert reopened.pdf is None
        for box in (reopened.meld_result, reopened.unmeld_result):
            assert box.path is None and box.instate(["disabled"])
        reopened.select(latest_pdf, False)
        assert reopened.unmeld_result.path is None and reopened.unmeld_result.instate(["disabled"])
        reopened.start_unmeld()
        assert reopened.unmeld_result.path.is_dir() and reopened.unmeld_result.instate(["!disabled"])
        assert reopened.meld_result.path is None and reopened.meld_result.instate(["disabled"])
    finally:
        reopened.close()


def test_original_warning_cancel_and_choose_marked_copy(open_window, submissions_zip, tmp_path, monkeypatch):
    from moodlemeld import app as ui

    app = open_window()
    try:
        app.select(submissions_zip, True)
        for _, _, remove in list(app.questions):
            remove.invoke()
        app.start_meld()
        original = app.pdf
        original.touch()  # A timestamp change alone should not bypass the warning.
        marked = tmp_path / "Marked on iPad.pdf"
        with pymupdf.open(original) as doc:
            doc[1].add_text_annot((50, 80), "Check the units")
            doc.save(marked)

        confirm = Mock(side_effect=["cancel", "choose", "choose"])
        monkeypatch.setattr(app, "confirm_original_pdf", confirm)
        picker = Mock(side_effect=["", str(marked)])
        monkeypatch.setattr(ui.filedialog, "askopenfilename", picker)
        app.start_unmeld()
        picker.assert_not_called()
        app.start_unmeld()  # Cancelled picker leaves the original preselected.
        assert app.pdf == original and app.unmeld_result.path is None
        app.start_unmeld()
        assert app.pdf == marked and app.unmeld_button.instate(["!disabled"])
        assert app.unmeld_result.path is None and not app.feedback_dir.exists()
        app.zip_feedback.set(False)
        app.start_unmeld()
        assert confirm.call_count == 3
        result = app.unmeld_result.path
        assert not (result / "Feedback.zip").exists()
        with pymupdf.open(next((result / "Feedback").rglob("answer.pdf"))) as returned:
            page = returned[0]
            assert any(a.info["content"] == "Check the units" for a in page.annots())
    finally:
        app.close()


@pytest.mark.parametrize("explicitly_reselect", [True, False], ids=["manual-original", "marked-in-place"])
def test_original_warning_distinguishes_manual_selection_and_edits(open_window, submissions_zip, monkeypatch,
                                                                  explicitly_reselect):
    from moodlemeld import app as ui

    app = open_window()
    try:
        app.select(submissions_zip, True)
        app.start_meld()
        original = app.pdf
        confirm = Mock(side_effect=["cancel"])
        monkeypatch.setattr(app, "confirm_original_pdf", confirm)
        grade_review = Mock(side_effect=AssertionError("Unexpected grade review"))
        monkeypatch.setattr(ui, "GradeReview", grade_review)
        app.start_unmeld()  # Scored packets also check before opening the grade review.
        confirm.assert_called_once()
        grade_review.assert_not_called()
        if explicitly_reselect:
            app.select(original, False)
            grade_review.side_effect = None
            grade_review.return_value.result = {1: [4, 3]}
            monkeypatch.setattr(app.root, "wait_window", Mock())
            app.start_unmeld()
            grade_review.assert_called_once()
        else:
            with pymupdf.open(original) as doc:
                page = doc[-1]
                for field in page.widgets():
                    if "_q" in field.field_name:
                        field.field_value = "4"
                        field.update()
                doc.saveIncr()
            app.start_unmeld()
        assert (app.unmeld_result.path / "Marks.xlsx").is_file()
        confirm.assert_called_once()
    finally:
        app.close()
