"""Regression for the submission chooser's clipped label on Windows."""

from unittest.mock import Mock

import pytest

tk = pytest.importorskip("tkinter")
from tkinter import filedialog, font

from prototype.app import App


def test_drop_zones_fit_their_labels_and_browse_without_drag_and_drop(tmp_path, monkeypatch):
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    app = App(root, drops_enabled=False)
    try:
        assert app.source_zone.winfo_class() == app.pdf_zone.winfo_class() == "TButton"
        for zone in (app.source_zone, app.pdf_zone):
            assert zone.winfo_reqwidth() >= font.nametofont("TkDefaultFont").measure(zone.cget("text"))

        popup = Mock()
        monkeypatch.setattr(app.source_menu, "tk_popup", popup)
        app.source_zone.invoke()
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
        app.pdf_zone.invoke()
        assert app.source == archive and app.source_zone.cget("text") == archive.name
        assert app.pdf == marked and app.pdf_zone.cget("text") == marked.name
    finally:
        app.close()
