"""Check that the desktop controls pass their selected options to the workflow."""

from types import SimpleNamespace
from threading import Event
from unittest.mock import Mock, call

import pytest

tk = pytest.importorskip("tkinter")
from moodlemeld import app as ui
from moodlemeld.preferences import WarningThresholds


@pytest.fixture
def app(monkeypatch, tmp_path):
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    monkeypatch.setattr(ui, "load_thresholds", WarningThresholds)
    monkeypatch.setattr(ui, "results_root", lambda: tmp_path / "results")
    def save(directory, name, write):
        path = directory / name
        write(path)
        if path.suffix == ".pdf":
            directory.mkdir(parents=True, exist_ok=True)
            path.touch()
        return path
    monkeypatch.setattr(ui, "save_result", save)
    for dialog in ("asksaveasfilename", "askdirectory"):
        monkeypatch.setattr(ui.filedialog, dialog, lambda **kw: pytest.fail("Unexpected destination prompt"))
    window = ui.App(root, drops_enabled=False)
    window.report = Mock()
    window.plan = SimpleNamespace(included_count=1, total_count=1, skipped_folders=(), omitted_files=(),
                                  unknown_folders=(), details=())
    monkeypatch.setattr(ui, "scan_submissions", Mock(return_value=window.plan))
    monkeypatch.setattr(ui, "inspect_submission_pdfs", Mock(return_value=()))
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


@pytest.mark.parametrize("source_first", [True, False])
def test_sections_follow_their_own_input_and_busy_state(app, tmp_path, monkeypatch, source_first):
    def check(meld, unmeld):
        meld_controls = [control(app, label) for label in
                         ("Meld", "Show names on submissions", "Show ID numbers on submissions", "+")]
        assert control(app, "Preferences…").instate(["disabled" if app.busy else "!disabled"])
        meld_controls.extend(widget for row in app.questions for widget in row)
        assert all(widget.instate(["!disabled" if meld else "disabled"]) for widget in meld_controls)
        for label in ("Unmeld", "Add marker initials to marksheets", "Zip unmelded folder"):
            assert control(app, label).instate(["!disabled" if unmeld else "disabled"])
        initials_enabled = unmeld and app.show_marker_initials.get()
        assert app.initials_entry.instate(["!disabled" if initials_enabled else "disabled"])

    pdf = tmp_path / "Marked.pdf"
    pdf.touch()
    monkeypatch.setattr(ui.messagebox, "showerror", Mock())
    assert not app.select(pdf, True)
    assert not app.select(tmp_path, False)
    app.add_button.invoke()
    app.questions[0][2].invoke()
    assert app.get_questions() == [("Q1", 10), ("Q2", 5)]
    check(False, False)
    picker = Mock()
    monkeypatch.setattr(app, "pick_pdf", picker)
    app.unmeld_button.invoke()
    app.start_unmeld()
    picker.assert_not_called()
    for is_source in (source_first, not source_first):
        assert app.select(tmp_path if is_source else pdf, is_source)
        if is_source:
            app.add_button.invoke()
            assert app.questions[-1][0].get() == "Q3"
        else:
            control(app, "Add marker initials to marksheets").invoke()
            assert app.show_marker_initials.get()
        check(app.source is not None, app.pdf is not None)
        app.set_busy(True)
        check(False, False)
        app.set_busy(False)
        check(app.source is not None, app.pdf is not None)


@pytest.mark.parametrize("wide", [True, False])
def test_input_action_result_and_settings_follow_the_same_order_in_both_panes(app, wide):
    narrow_width = app.wide_threshold - 1
    app.layout_workflow(narrow_width if wide else app.wide_threshold)
    app.layout_workflow(app.wide_threshold if wide else narrow_width)
    for zone, caption, result, option in (
        (app.source_zone, "Meld", app.meld_result, "Show names on submissions"),
        (app.pdf_zone, "Unmeld", app.unmeld_result, "Add marker initials to marksheets"),
    ):
        button = control(app, caption)
        options = control(app, option).master
        assert isinstance(options, ui.ttk.LabelFrame) and options.cget("text") == "Options"
        widgets = (zone, button, result, options)
        assert all(widget.master is zone.master for widget in widgets)
        positions = [(int(widget.grid_info()["row"]), int(widget.grid_info()["column"])) for widget in widgets]
        assert positions[:3] == ([(0, 0), (0, 1), (0, 2)] if wide else [(0, 0), (1, 0), (2, 0)])
        assert positions[-1][0] > positions[2][0]
        assert str(button.grid_info()["sticky"]) == ""
        assert str(button.cget("compound")) == ("bottom" if wide else "right")
        assert button.cget("image")[0] == str(app.right_arrow if wide else app.down_arrow)
    meld_options = control(app, "Show names on submissions").master
    assert control(app, "Show ID numbers on submissions").master is meld_options
    preferences = control(app, "Preferences…")
    assert preferences.master is app.folder_button.master
    assert int(preferences.grid_info()["column"]) == 0
    assert int(preferences.grid_info()["row"]) == preferences.master.grid_size()[1] - 1
    return_options = control(app, "Add marker initials to marksheets").master
    assert control(app, "Zip unmelded folder").master is return_options
    assert app.initials_entry.master is return_options
    questions = app.question_canvas.master.master
    assert isinstance(questions, ui.ttk.LabelFrame) and questions.cget("text") == "Mark scheme"
    assert app.list_rows.grid_slaves(row=0, column=0)[0].cget("text") == "Question name"
    assert questions.master is meld_options.master
    assert int(questions.grid_info()["row"]) > int(meld_options.grid_info()["row"])


def test_meld_controls_pass_name_and_number_independently(app, tmp_path, monkeypatch):
    app.select(tmp_path, True)
    output = app.marking_dir / f"{tmp_path.name} marking.pdf"
    meld = Mock()
    monkeypatch.setattr(ui, "meld", meld)
    names = control(app, "Show names on submissions")
    numbers = control(app, "Show ID numbers on submissions")
    submit = control(app, "Meld")

    assert numbers.instate(['selected'])
    numbers.invoke()
    names.invoke()
    submit.invoke()
    names.invoke()
    numbers.invoke()
    submit.invoke()
    args = (tmp_path, app.get_questions(), output)
    assert meld.call_args_list == [
        call(*args, show_student_names=True, show_student_numbers=False, max_pdfs_per_student=9,
             plan=app.plan, progress=app.report),
        call(*args, show_student_names=False, show_student_numbers=True, max_pdfs_per_student=9,
             plan=app.plan, progress=app.report),
    ]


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
    initials = control(app, "Add marker initials to marksheets")
    submit = control(app, "Unmeld")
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
    args = (source, inspect.return_value, {1: [4]}, app.feedback_dir / "Marked feedback")
    assert export.call_args_list == [
        call(*args, marker_initials="MK", zip_feedback=True, progress=app.report),
        call(*args, marker_initials="", zip_feedback=False, progress=app.report),
    ]


def test_empty_question_list_melds_annotations_and_adding_a_question_restores_scores(app, tmp_path, monkeypatch):
    app.select(tmp_path, True)
    output = app.marking_dir / f"{tmp_path.name} marking.pdf"
    meld = Mock()
    monkeypatch.setattr(ui, "meld", meld)
    assert all(button.cget("text") != "Annotation-only marking" for button in app.buttons)
    for _, _, remove in list(app.questions):
        remove.invoke()
    control(app, "Meld").invoke()
    meld.assert_called_once_with(tmp_path, [], output, show_student_names=False, show_student_numbers=True,
                                 max_pdfs_per_student=9, plan=app.plan, progress=app.report)
    app.add_button.invoke()
    error = Mock()
    monkeypatch.setattr(ui.messagebox, "showerror", error)
    control(app, "Meld").invoke()
    error.assert_called_once()
    assert meld.call_count == 1
    app.questions[0][1].insert(0, "3")
    control(app, "Meld").invoke()
    assert meld.call_args.args == (tmp_path, [("Q1", 3)], output)


def test_unmeld_annotation_only_packet_bypasses_scores(app, tmp_path, monkeypatch):
    source = tmp_path / "Annotated.pdf"
    source.touch()
    app.select(source, False)
    packet = SimpleNamespace(questions=[], students=[SimpleNamespace(sid=1, folder="Participant_4")])
    monkeypatch.setattr(ui, "inspect_packet", lambda pdf, progress: packet)
    export = Mock()
    monkeypatch.setattr(ui, "export_packet", export)
    control(app, "Unmeld").invoke()
    destination = app.feedback_dir / "Annotated feedback"
    export.assert_called_once_with(source, packet, {}, destination, marker_initials="", zip_feedback=True,
                                   progress=app.report)
    app.finished.assert_called_once_with("Feedback saved for 1 submission.", app.unmeld_result, destination, ())


def test_selected_input_icons_follow_the_file_type(app, tmp_path):
    archive, pdf = tmp_path / "Work.ZIP", tmp_path / "Marked.PDF"
    archive.touch()
    pdf.touch()
    for path, source, kind in [(tmp_path, True, "folder"), (archive, True, "zip"), (pdf, False, "pdf")]:
        app.select(path, source)
        zone = app.source_zone if source else app.pdf_zone
        assert zone.cget("text") == path.name
        assert app.root.tk.splitlist(zone.cget("image")) == (str(app.file_icons[kind]),)
        assert str(zone.cget("compound")) == "top"
    for box in (app.meld_result, app.unmeld_result):
        assert str(box.cget("compound")) == "top"


def test_long_names_fit_the_boxes_without_changing_the_selected_path(app, tmp_path, monkeypatch):
    pdf = tmp_path / ("Week 3 coursework " * 4 + "marked.pdf")
    pdf.touch()
    for widget in (app.pdf_zone, app.meld_result):
        monkeypatch.setattr(widget, "winfo_width", lambda: 220)
    app.select(pdf, False)
    app.meld_result.show(pdf)
    for widget in (app.pdf_zone, app.meld_result):
        line = widget.cget("text").splitlines()[0]
        assert "…" in line and line.startswith("Week") and line.endswith("marked.pdf")
        assert ui.font.nametofont("TkDefaultFont", root=widget).measure(line) < 220
    assert app.pdf == app.meld_result.path == pdf


def test_filename_wraps_below_icon_and_unwraps_on_resize(app, tmp_path, monkeypatch):
    pdf = tmp_path / "Assignment 1 marked.pdf"
    pdf.touch()
    measure = ui.font.nametofont("TkDefaultFont", root=app.root).measure
    zone = app.pdf_zone
    padding = zone.winfo_pixels("18p")
    monkeypatch.setattr(zone, "winfo_width", lambda: padding + measure("Assignment 1"))
    app.select(pdf, False)
    assert zone.cget("text") == "Assignment 1\nmarked.pdf"
    monkeypatch.setattr(zone, "winfo_width", lambda: padding + measure(pdf.name))
    ui.show_filename(zone, pdf)
    assert zone.cget("text") == pdf.name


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
    app.review_submissions(tmp_path, [], {}, app.plan)
    summary, details, button = confirm.call_args.args
    assert "1 of 2 folders contain PDFs" in summary
    assert details == app.plan.details and button == "Meld 1 submission"
    if accept:
        assert meld.call_args.kwargs["plan"] is app.plan
        app.finished.assert_called_once_with("Marking PDF saved for 1 submission.", app.meld_result,
                                            app.marking_dir / f"{tmp_path.name} marking.pdf", details)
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
    app.review_submissions(tmp_path, [], {}, app.plan)
    assert "one subfolder per submission" in info.call_args.args[1]
    dialog.assert_not_called()
    meld.assert_not_called()
    app.plan.total_count = 1
    app.plan.skipped_folders = ("Empty",)
    app.plan.details = ("Empty — no PDFs",)
    app.review_submissions(tmp_path, [], {}, app.plan)
    assert len(dialog.call_args.args) == 2
    meld.assert_not_called()
    dialog.reset_mock()
    app.plan.included_count = 1
    app.plan.skipped_folders = ()
    app.plan.unknown_folders = ("Unusual",)
    app.plan.details = ui.identity_warnings(app.plan.unknown_folders)
    app.review_submissions(tmp_path, [], {}, app.plan)
    dialog.assert_not_called()
    assert app.finished.call_args.args[-1] == app.plan.details


@pytest.mark.parametrize("accept", [False, True])
def test_preferences_apply_to_meld_and_pdf_warnings_can_be_reviewed(app, tmp_path, monkeypatch, accept):
    thresholds = WarningThresholds(size_mib=2.5, first_page_annotations=0, max_pdfs_per_student=14)
    edit = Mock(side_effect=[thresholds, None])
    monkeypatch.setattr(ui, "edit_thresholds", edit)
    app.select(tmp_path, True)
    preferences = control(app, "Preferences…")
    preferences.invoke()
    preferences.invoke()
    assert edit.call_args.args == (app.root, thresholds)

    details = ("Curie Marie_456/work.pdf — 3 annotations on the first page",)
    ui.inspect_submission_pdfs.return_value = details
    output = app.marking_dir / f"{tmp_path.name} marking.pdf"
    confirm = Mock(return_value=accept)
    monkeypatch.setattr(app, "warnings_dialog", confirm)
    meld = Mock()
    monkeypatch.setattr(ui, "meld", meld)
    app.start_meld()
    ui.scan_submissions.assert_called_once_with(tmp_path, max_pdfs_per_student=14)
    ui.inspect_submission_pdfs.assert_called_once_with(app.plan, thresholds, progress=app.report)
    assert "1 PDF may be slow" in confirm.call_args.args[0]
    assert confirm.call_args.args[1:] == (details, "Meld 1 submission")
    if accept:
        assert meld.call_args.kwargs["max_pdfs_per_student"] == 14
        app.finished.assert_called_once_with("Marking PDF saved for 1 submission.", app.meld_result, output, details)
    else:
        meld.assert_not_called()
        assert app.status.get() == "Meld cancelled."


def test_each_result_box_retains_and_opens_its_own_output(app, tmp_path, monkeypatch):
    pdf = tmp_path / "Melded work.pdf"
    folder = tmp_path / "Returned work"
    folder.mkdir()
    pdf.touch()
    opener = Mock()
    monkeypatch.setattr(ui, "open_saved_path", opener)
    for box, label in ((app.meld_result, "Melded PDF"), (app.unmeld_result, "Feedback folder")):
        assert box.winfo_manager() == "grid" and label in box.cget("text")
        assert box.path is None and box.start_drag(None) == "refuse_drop"
        assert box.instate(["disabled"]) and not box.tk.getboolean(box.cget("takefocus"))
        box.open_result(None)
    opener.assert_not_called()
    ui.App.finished(app, "PDF saved", app.meld_result, pdf, ())
    assert app.output_folder == pdf.parent and app.unmeld_result.path is None
    assert app.meld_result.instate(["!disabled"]) and app.unmeld_result.instate(["disabled"])
    ui.App.finished(app, "Feedback saved", app.unmeld_result, folder, ())
    assert app.output_folder == folder
    for box, path in ((app.meld_result, pdf), (app.unmeld_result, folder)):
        assert box.path == path and box.winfo_manager() == "grid"
        assert box.instate(["!disabled"]) and box.tk.getboolean(box.cget("takefocus"))
        assert path.name in box.cget("text")
        assert "Drag" not in box.cget("text")  # TkDND unavailable in this fixture.
        box.open_result(None)
        opener.assert_called_with(path, app.root)


def test_switching_assignments_clears_only_the_changed_panes_result(app, tmp_path):
    first, second = tmp_path / "A", tmp_path / "B"
    for folder in (first, second):
        folder.mkdir()
        (folder / "Marked.pdf").touch()
    feedback = first / "Feedback"
    feedback.mkdir()
    app.select(first, True)
    ui.App.finished(app, "Melded", app.meld_result, first / "Marked.pdf", ())
    ui.App.finished(app, "Feedback saved", app.unmeld_result, feedback, ("Earlier warning",))

    app.select(first / "Marked.pdf", False)
    assert app.unmeld_result.path == feedback
    app.select(second, True)
    assert app.meld_result.path is None
    assert app.unmeld_result.path == feedback and app.status.get() == "Feedback saved"
    app.select(second / "Marked.pdf", False)
    for box in (app.meld_result, app.unmeld_result):
        assert box.path is None and box.instate(["disabled"])
        assert box.start_drag(None) == "refuse_drop" and box.cget("text") == box.empty_text
    assert app.status.get() == "" and app.output_folder is None
    assert not app.folder_button.winfo_manager() and not app.details_button.winfo_manager()
    assert feedback.is_dir() and (first / "Marked.pdf").is_file()


def test_drag_offers_one_native_copy_even_with_spaces_and_braces(app, tmp_path):
    if not ui.enable_drops(app.root):
        pytest.skip("TkDND unavailable")
    box = ui.ResultBox(app.root, app.file_icons["pdf"], app.file_icons["pdf_disabled"],
                       app.tooltips, True, "Melded PDF will appear here")
    tkapp = app.root.tk
    system = tkapp.call("tk", "windowingsystem")
    command = {"win32": "_DoDragDrop", "aqua": "macdnd::dodragdrop", "x11": "xdnd::_dodragdrop"}[system]
    transport = tkapp.call("namespace", "eval", "::tkdnd", ("namespace", "which", command))
    # Exercise TkDND's actual DragInit binding and type conversion, stopping at
    # the call that would otherwise wait for a user to release the mouse.
    tkapp.call("rename", transport, transport + "_original")
    calls = []

    def capture(source, actions, types, data, *args):
        calls.append((actions, tkapp.splitlist(types), tkapp.splitlist(tkapp.splitlist(data)[0])))
        return "copy"

    tkapp.createcommand(transport, capture)
    try:
        pdf = tmp_path / "Élodie {paper #1.pdf"
        pdf.touch()
        folder = tmp_path / "Feedback for seminar"
        folder.mkdir()
        for path in (pdf, folder):
            box.show(path)
            tkapp.call("tkdnd::_init_drag", 1, str(box), 0, 1, 1, 1, 1)
            actions, types, data = calls[-1]
            assert actions == "copy" and types
            if system == "win32":
                assert "CF_HDROP" in types
            assert data == (path.as_uri() if system == "x11" else str(path),)
        folder.rmdir()
        tkapp.call("tkdnd::_init_drag", 1, str(box), 0, 1, 1, 1, 1)
        assert len(calls) == 2
    finally:
        tkapp.deletecommand(transport)
        tkapp.call("rename", transport + "_original", transport)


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
        ui.App.finished(app, "Feedback saved for 1 submission.", app.unmeld_result, folder, ("Example warning",))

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
