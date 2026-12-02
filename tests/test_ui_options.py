"""Check that the desktop controls pass their selected options to the workflow."""

from types import SimpleNamespace
from threading import Event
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
    window.report = Mock()
    window.plan = SimpleNamespace(included_count=1, total_count=1, skipped_folders=(), omitted_files=(),
                                  unknown_folders=(), details=())
    monkeypatch.setattr(ui, "scan_submissions", Mock(return_value=window.plan))
    monkeypatch.setattr(window, "run", lambda status, task, completed: completed(task(window.report)))
    monkeypatch.setattr(window, "finished", Mock())
    try:
        yield window
    finally:
        # Even a failed test can leave a job flagged busy. Tear down directly
        # so the production close-confirmation dialog never blocks a test runner.
        window.executor.shutdown(wait=True, cancel_futures=True)
        window.tooltips.hide()
        root.destroy()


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
        call(*args, show_student_names=True, show_student_numbers=False, plan=app.plan, progress=app.report),
        call(*args, show_student_names=False, show_student_numbers=True, plan=app.plan, progress=app.report),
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
                                 show_student_numbers=True, replace_existing=previous, plan=app.plan, progress=app.report)


def test_unmeld_controls_validate_initials_and_pass_optional_zip(app, tmp_path, monkeypatch):
    source = tmp_path / "Marked.pdf"
    source.touch()
    app.select(source, False)
    packet = SimpleNamespace(questions=[("Q1", 5)], students=[SimpleNamespace(
        sid=1, folder="Student_1_assignsubmission", scores=[4], issues=[None])])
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
        call(*args, marker_initials="MK", zip_feedback=True, progress=app.report),
        call(*args, marker_initials="", zip_feedback=False, progress=app.report),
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
    meld.assert_called_once_with(tmp_path, [], output, show_student_names=False, show_student_numbers=True,
                                 plan=app.plan, progress=app.report)
    toggle.invoke()
    assert app.list_frame.winfo_manager() == "grid"
    app.questions[-1][1].insert(0, "3")
    assert app.get_questions() == [("Q1", 10), ("Q2", 5), ("Working", 3)]


def test_unmeld_annotation_only_packet_bypasses_scores(app, tmp_path, monkeypatch):
    source = tmp_path / "Annotated.pdf"
    source.touch()
    app.select(source, False)
    packet = SimpleNamespace(questions=[], students=[SimpleNamespace(sid=1, folder="Participant_4")])
    monkeypatch.setattr(ui, "inspect_packet", lambda pdf, progress: packet)
    export = Mock()
    monkeypatch.setattr(ui, "export_packet", export)
    monkeypatch.setattr(ui.filedialog, "askdirectory", lambda **kwargs: str(tmp_path))
    control(app, "Unmeld…").invoke()
    destination = tmp_path / "Annotated feedback"
    export.assert_called_once_with(source, packet, {}, destination, marker_initials="", zip_feedback=True,
                                   progress=app.report)
    app.finished.assert_called_once_with("Feedback saved for 1 submission.", destination, ())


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


@pytest.mark.parametrize("accept", [False, True])
def test_meld_preflight_confirms_omissions_and_keeps_warning_details(app, tmp_path, monkeypatch, accept):
    app.plan.total_count = 2
    app.plan.skipped_folders = ("Empty",)
    app.plan.omitted_files = ("Included/notes.docx",)
    app.plan.details = ("Empty — no PDFs", "Included/notes.docx — omitted")
    confirm = Mock(return_value=accept)
    monkeypatch.setattr(app, "warnings_dialog", confirm)
    meld = Mock()
    monkeypatch.setattr(ui, "meld", meld)
    app.review_submissions(tmp_path, [], tmp_path / "packet.pdf", {}, app.plan)
    summary, details, button = confirm.call_args.args
    assert "1 of 2 folders contain PDFs" in summary
    assert details == app.plan.details and button == "Meld 1 submission"
    if accept:
        assert meld.call_args.kwargs["plan"] is app.plan
        app.finished.assert_called_once_with("Marking PDF saved for 1 submission.", tmp_path, details)
    else:
        meld.assert_not_called()
        app.finished.assert_not_called()


def test_no_eligible_pdfs_stops_and_unknown_names_do_not_prompt(app, tmp_path, monkeypatch):
    dialog = Mock()
    monkeypatch.setattr(app, "warnings_dialog", dialog)
    meld = Mock()
    monkeypatch.setattr(ui, "meld", meld)
    app.plan.included_count = 0
    app.plan.total_count = 0
    info = Mock()
    monkeypatch.setattr(ui.messagebox, "showinfo", info)
    app.review_submissions(tmp_path, [], tmp_path / "packet.pdf", {}, app.plan)
    assert "one subfolder per submission" in info.call_args.args[1]
    dialog.assert_not_called()
    meld.assert_not_called()
    app.plan.total_count = 1
    app.plan.skipped_folders = ("Empty",)
    app.plan.details = ("Empty — no PDFs",)
    app.review_submissions(tmp_path, [], tmp_path / "packet.pdf", {}, app.plan)
    assert len(dialog.call_args.args) == 2
    meld.assert_not_called()
    dialog.reset_mock()
    app.plan.included_count = 1
    app.plan.skipped_folders = ()
    app.plan.unknown_folders = ("Unusual",)
    app.plan.details = ui.identity_warnings(app.plan.unknown_folders)
    app.review_submissions(tmp_path, [], tmp_path / "packet.pdf", {}, app.plan)
    dialog.assert_not_called()
    assert app.finished.call_args.args[-1] == app.plan.details


def test_progress_is_shown_during_background_work_and_completion_actions_open(app, tmp_path, monkeypatch):
    reported = Event()
    release = Event()
    polls = []
    # Drive this task's own main-thread callbacks instead of dispatching native
    # window events belonging to this or any previously withdrawn test window.
    monkeypatch.setattr(app.root, "after", lambda delay, callback: polls.append(callback))
    error = Mock()
    monkeypatch.setattr(ui.messagebox, "showerror", error)

    def task(report):
        report("Checking page 2 of 5", 2, 5)
        reported.set()
        release.wait()
        return tmp_path

    def complete(folder):
        ui.App.finished(app, "Feedback saved for 1 submission.", folder, ("Example warning",))

    ui.App.run(app, "Checking…", task, complete)
    try:
        assert app.indeterminate
        assert reported.wait(5)
        polls.pop(0)()
        assert app.status.get() == "Checking page 2 of 5"
        assert app.progress_bar["maximum"] == 5 and app.progress_bar["value"] == 2
    finally:
        release.set()
        # This executor has one worker, so this barrier runs after the task.
        app.executor.submit(lambda: None).result(timeout=5)
        polls.pop(0)()
    error.assert_not_called()
    assert not app.busy
    assert not app.progress_bar.winfo_manager()
    assert app.status.get() == "Feedback saved for 1 submission."
    assert app.folder_button.winfo_manager() and app.details_button.winfo_manager()
    dialog = Mock()
    monkeypatch.setattr(app, "warnings_dialog", dialog)
    app.details_button.invoke()
    dialog.assert_called_once_with(app.status.get(), ("Example warning",))
    open_folder = Mock()
    if ui.sys.platform == "win32":
        monkeypatch.setattr(ui.os, "startfile", open_folder)
        app.folder_button.invoke()
        open_folder.assert_called_once_with(tmp_path)
    else:
        monkeypatch.setattr(ui.subprocess, "Popen", open_folder)
        app.folder_button.invoke()
        open_folder.assert_called_once_with(["open" if ui.sys.platform == "darwin" else "xdg-open", str(tmp_path)])
