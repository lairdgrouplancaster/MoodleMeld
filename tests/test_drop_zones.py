"""File drops and browsing through the two desktop input fields."""

from unittest.mock import Mock

import pytest

tk = pytest.importorskip("tkinter")
from tkinter import filedialog, font

from moodlemeld import app as ui


def open_app(tmp_path, monkeypatch, *, drops):
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    if drops and not ui.enable_drops(root):
        root.destroy()
        pytest.skip("TkDND unavailable")
    monkeypatch.setattr(ui, "results_root", lambda: tmp_path / "results")
    return ui.App(root, drops_enabled=drops)


def test_drop_fields_fit_their_labels_and_browse_without_drag_and_drop(tmp_path, monkeypatch):
    app = open_app(tmp_path, monkeypatch, drops=False)
    try:
        for zone in (app.source_zone, app.pdf_zone):
            assert isinstance(zone, ui.DropField)
            assert zone.bind("<Return>") and zone.bind("<space>")
            assert zone.winfo_reqwidth() >= font.nametofont("TkDefaultFont").measure(zone.cget("text"))

        popup = Mock()
        monkeypatch.setattr(app.source_menu, "tk_popup", popup)
        app.source_zone.event_generate("<Button-1>")
        popup.assert_called_once()

        monkeypatch.setattr(filedialog, "askdirectory", lambda **kwargs: str(tmp_path))
        app.source_menu.invoke(0)
        assert app.source == tmp_path
        assert app.source_zone.cget("text") == tmp_path.name

        archive = tmp_path / "Class submissions.zip"
        marked = tmp_path / "Marked class.pdf"
        archive.touch()
        marked.touch()
        monkeypatch.setattr(filedialog, "askopenfilename", Mock(side_effect=[str(archive), str(marked)]))
        app.source_menu.invoke(1)
        app.pdf_zone.event_generate("<Button-1>")
        assert app.source == archive and app.source_zone.cget("text") == archive.name
        assert app.pdf == marked and app.pdf_zone.cget("text") == marked.name
    finally:
        app.close()


def test_native_fields_highlight_accept_and_refuse_file_drops(tmp_path, monkeypatch):
    app = open_app(tmp_path, monkeypatch, drops=True)
    dnd = app.root.tk.call
    folder = tmp_path / "Student folders"
    archive = tmp_path / "Week {3} work.zip"
    marked = tmp_path / "Marked sheets.PDF"
    folder.mkdir()
    archive.touch()
    marked.touch()
    error = Mock()
    monkeypatch.setattr(ui.messagebox, "showerror", error)

    def enter(field):
        types = dnd("tkdnd::platform_specific_types", ui.DND_FILES)
        dnd("tkdnd::generic::SetDroppedData", "")
        dnd("tkdnd::generic::HandleEnter", field, 1, types, types, "copy", "")
        return dnd("tkdnd::generic::HandlePosition", field, 1, "", 10, 10)

    def drop(field, *paths):
        dnd("tkdnd::generic::SetDroppedData", tuple(str(path) for path in paths))
        return dnd("tkdnd::generic::HandleDrop", field, 1, "", 10, 10, 0)

    try:
        left, right = app.source_zone, app.pdf_zone
        assert (left.cget("text"), right.cget("text")) == ("Drop a folder or ZIP here", "Drop a marked PDF here")
        assert all(str(zone.cget("cursor")) == "hand2" for zone in (left, right))
        for field, path in ((left, folder), (left, archive), (right, marked)):
            assert enter(field) == "copy"
            assert field.instate(["alternate"])
            assert drop(field, path) == "copy"
            assert field.instate(["!alternate"]) and field.cget("text") == path.name
        assert (app.source, app.pdf) == (archive, marked)

        assert enter(right) == "copy"
        dnd("tkdnd::generic::HandleLeave")
        assert right.instate(["!alternate"])
        for field, paths in ((left, (marked,)), (right, (folder,)), (left, (folder, archive))):
            assert enter(field) == "copy"
            assert drop(field, *paths) == "refuse_drop"
            assert field.instate(["!alternate"])
        assert error.call_count == 3
        assert (app.source, app.pdf) == (archive, marked)

        app.set_busy(True)
        assert enter(left) == "refuse_drop" and left.instate(["!alternate"])
        assert drop(left, folder) == "refuse_drop" and app.source == archive
        popup = Mock()
        monkeypatch.setattr(app.source_menu, "tk_popup", popup)
        left.event_generate("<Button-1>")
        popup.assert_not_called()
    finally:
        app.set_busy(False)
        app.close()
