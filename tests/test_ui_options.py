"""Check that the desktop controls pass their selected options to the workflow."""

from types import SimpleNamespace
from unittest.mock import Mock, call

import pytest

tk = pytest.importorskip("tkinter")
from prototype import app as ui


@pytest.fixture
def app(monkeypatch):
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    window = ui.App(root, drops_enabled=False)
    monkeypatch.setattr(window, "run", lambda status, task, completed: completed(task()))
    monkeypatch.setattr(window, "finished", Mock())
    try:
        yield window
    finally:
        window.close()


def control(app, caption):
    return next(button for button in app.buttons if button.cget("text") == caption)


def test_meld_controls_pass_name_and_number_independently(app, tmp_path, monkeypatch):
    app.select(tmp_path, True)
    output = tmp_path / "marking.pdf"
    monkeypatch.setattr(ui.filedialog, "asksaveasfilename", lambda **kwargs: str(output))
    meld = Mock()
    monkeypatch.setattr(ui, "meld", meld)
    names = control(app, "Show student names")
    numbers = control(app, "Show student numbers")
    submit = control(app, "Meld…")

    assert numbers.instate(['selected'])
    numbers.invoke()
    names.invoke()
    submit.invoke()
    names.invoke()
    numbers.invoke()
    submit.invoke()
    args = (tmp_path, app.get_questions(), output)
    assert meld.call_args_list == [
        call(*args, show_student_names=True, show_student_numbers=False),
        call(*args, show_student_names=False, show_student_numbers=True),
    ]


def test_replace_uses_save_dialog_confirmation(app, tmp_path, monkeypatch):
    app.select(tmp_path, True)
    output = tmp_path / "previous marking.pdf"
    output.write_bytes(b"previous packet")
    # A cancelled Save dialog returns an empty string. An accepted replacement
    # returns the path after the dialog has obtained confirmation.
    picker = Mock(side_effect=["", str(output)])
    meld = Mock()
    monkeypatch.setattr(ui.filedialog, "asksaveasfilename", picker)
    monkeypatch.setattr(ui, "meld", meld)
    app.start_meld()
    meld.assert_not_called()
    app.finished.assert_not_called()
    assert output.read_bytes() == b"previous packet"

    previous = output.stat()
    app.start_meld()
    assert all(c.kwargs["confirmoverwrite"] for c in picker.call_args_list)
    meld.assert_called_once_with(tmp_path, app.get_questions(), output, show_student_names=False,
                                 show_student_numbers=True, replace_existing=previous)


def test_unmeld_controls_validate_initials_and_pass_optional_zip(app, tmp_path, monkeypatch):
    source = tmp_path / "Marked.pdf"
    source.touch()
    app.select(source, False)
    packet = SimpleNamespace(questions=[("Q1", 5)], students=[SimpleNamespace(sid=1, scores=[4], issues=[None])])
    inspect = Mock(return_value=packet)
    export = Mock()
    error = Mock()
    monkeypatch.setattr(ui, "inspect_packet", inspect)
    monkeypatch.setattr(ui, "export_packet", export)
    monkeypatch.setattr(ui.messagebox, "showerror", error)
    monkeypatch.setattr(ui.filedialog, "askdirectory", lambda **kwargs: str(tmp_path))
    initials = control(app, "Show marker initials")
    submit = control(app, "Unmeld…")
    control(app, "Annotation-only marking").invoke()  # Applies only to a new meld.

    assert app.initials_entry.instate(["disabled"])
    initials.invoke()
    assert app.initials_entry.instate(["!disabled"])
    app.initials_entry.insert(0, "  ")
    submit.invoke()
    error.assert_called_once()
    inspect.assert_not_called()
    export.assert_not_called()

    app.initials_entry.insert("end", "MK ")
    submit.invoke()
    initials.invoke()
    assert app.initials_entry.instate(["disabled"])
    control(app, "Zip unmelded folder").invoke()
    submit.invoke()
    args = (source, inspect.return_value, {1: [4]}, tmp_path / "Marked feedback")
    assert export.call_args_list == [
        call(*args, marker_initials="MK", zip_feedback=True),
        call(*args, marker_initials="", zip_feedback=False),
    ]


def test_annotation_only_meld_hides_questions_and_preserves_drafts(app, tmp_path, monkeypatch):
    app.select(tmp_path, True)
    output = tmp_path / "marking.pdf"
    monkeypatch.setattr(ui.filedialog, "asksaveasfilename", lambda **kwargs: str(output))
    meld = Mock()
    monkeypatch.setattr(ui, "meld", meld)
    toggle = control(app, "Annotation-only marking")
    assert toggle.instate(["!selected"])
    app.add_question("Working")
    toggle.invoke()
    assert not app.list_frame.winfo_manager()
    control(app, "Meld…").invoke()
    meld.assert_called_once_with(tmp_path, [], output, show_student_names=False, show_student_numbers=True)
    toggle.invoke()
    assert app.list_frame.winfo_manager() == "grid"
    app.questions[-1][1].insert(0, "3")
    assert app.get_questions() == [("Q1", 10), ("Q2", 5), ("Working", 3)]


def test_unmeld_annotation_only_packet_bypasses_scores(app, tmp_path, monkeypatch):
    source = tmp_path / "Annotated.pdf"
    source.touch()
    app.select(source, False)
    packet = SimpleNamespace(questions=[], students=[SimpleNamespace(sid=1)])
    monkeypatch.setattr(ui, "inspect_packet", lambda pdf: packet)
    export = Mock()
    monkeypatch.setattr(ui, "export_packet", export)
    monkeypatch.setattr(ui.filedialog, "askdirectory", lambda **kwargs: str(tmp_path))
    control(app, "Unmeld…").invoke()
    destination = tmp_path / "Annotated feedback"
    export.assert_called_once_with(source, packet, {}, destination, marker_initials="", zip_feedback=True)
    app.finished.assert_called_once_with("Feedback saved", destination)


def test_selected_input_icons_follow_the_file_type(app, tmp_path):
    archive, pdf = tmp_path / "Work.ZIP", tmp_path / "Marked.PDF"
    archive.touch()
    pdf.touch()
    for path, source, kind in [(tmp_path, True, "folder"), (archive, True, "zip"), (pdf, False, "pdf")]:
        app.select(path, source)
        zone = app.source_zone if source else app.pdf_zone
        assert zone.cget("text") == path.name
        assert app.root.tk.splitlist(zone.cget("image")) == (str(app.file_icons[kind]),)
        assert str(zone.cget("compound")) == "left"
