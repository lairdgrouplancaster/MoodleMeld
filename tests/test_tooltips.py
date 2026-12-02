"""Native Windows menus can be visible while their Tk window is unmapped."""

import pytest

tk = pytest.importorskip("tkinter")
from moodlemeld.tooltips import Tooltips


def test_active_native_menu_item_has_a_tooltip(monkeypatch):
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    try:
        button = tk.Button(root)
        menu = tk.Menu(button, tearoff=False)
        menu.add_command(label="Folder…")
        menu.activate(0)
        tips = Tooltips(root)
        monkeypatch.setattr(button, "winfo_viewable", lambda: True)
        monkeypatch.setattr(tk.Toplevel, "deiconify", lambda self: None)
        assert not menu.winfo_viewable()
        tips.show(menu, "Browse for a folder.", at_pointer=True)
        assert tips.popup.winfo_children()[0].cget("text") == "Browse for a folder."
        tips.hide()
        menu.activate("none")
        tips.show(menu, "Browse for a folder.", at_pointer=True)
        assert tips.popup is None
    finally:
        root.destroy()
