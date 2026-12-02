from concurrent.futures import ThreadPoolExecutor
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


def test_meld_unmeld_and_reopen_without_a_destination_prompt(tmp_path, monkeypatch):
    tk = pytest.importorskip("tkinter")
    from moodlemeld import app as ui

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    monkeypatch.setattr(ui, "results_root", lambda: tmp_path / "private results")
    for dialog in ("asksaveasfilename", "askdirectory", "askopenfilename"):
        monkeypatch.setattr(ui.filedialog, dialog, lambda **kw: pytest.fail("Unexpected file dialog"))
    archive = tmp_path / "Assignment 1.zip"
    with pymupdf.open() as doc, ZipFile(archive, "w") as zipped:
        doc.new_page().insert_text((20, 40), "An answer")
        zipped.writestr("Curie Marie_456_assignsubmission/answer.pdf", doc.tobytes())
    app = ui.App(root, drops_enabled=False)
    try:
        monkeypatch.setattr(app, "run", lambda status, task, done: done(task(None)))
        app.select(archive, True)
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
        assert app.unmeld_result.path != feedback and (feedback / "Feedback.zip").is_file()
        latest_feedback = app.unmeld_result.path
    finally:
        app.close()
    root = tk.Tk()
    root.withdraw()
    reopened = ui.App(root, drops_enabled=False)
    try:
        assert latest_pdf.is_file() and latest_feedback.is_dir()
        assert reopened.pdf is None
        for box in (reopened.meld_result, reopened.unmeld_result):
            assert box.path is None and box.instate(["disabled"])
        reopened.select(latest_pdf, False)
        assert reopened.unmeld_result.path is None and reopened.unmeld_result.instate(["disabled"])
        monkeypatch.setattr(reopened, "run", lambda status, task, done: done(task(None)))
        reopened.start_unmeld()
        assert reopened.unmeld_result.path.is_dir() and reopened.unmeld_result.instate(["!disabled"])
        assert reopened.meld_result.path is None and reopened.meld_result.instate(["disabled"])
    finally:
        reopened.close()
