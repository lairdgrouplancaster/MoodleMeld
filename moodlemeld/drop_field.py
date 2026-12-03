"""A keyboard-accessible file drop field for the desktop window."""

import tkinter as tk
from tkinter import ttk


def configure_drop_fields(root, style):
    background = style.lookup("TEntry", "fieldbackground") or "white"
    foreground = style.lookup("TLabel", "foreground") or "black"
    outline = style.lookup("TLabel", "foreground", ("disabled",)) or "#77828b"
    accent = style.lookup("Treeview", "background", ("selected",)) or "#28699c"
    selected_text = style.lookup("Treeview", "foreground", ("selected",)) or "white"
    unit = max(1, round(root.winfo_fpixels("1p")))
    size = 12 * unit

    def rgb(color):
        # PhotoImage.put needs RGB values for Windows system colours.
        return "#%02x%02x%02x" % tuple(channel // 257 for channel in root.winfo_rgb(color))

    def border(fill, edge, dashed=False):
        # Tk keeps the corners and tiles the edges, so the dashes keep their
        # spacing at any window width. The whole field is one native drop target.
        fill, edge = rgb(fill), rgb(edge)
        image = tk.PhotoImage(master=root, width=size, height=size)
        image.put(edge, to=(0, 0, size, size))
        inset = unit if dashed else 2 * unit
        image.put(fill, to=(inset, inset, size - inset, size - inset))
        if dashed:
            image.put(fill, to=(4 * unit, 0, 8 * unit, size))
            image.put(fill, to=(0, 4 * unit, size, 8 * unit))
        return image

    idle = border(background, outline, dashed=True)
    focused = border(background, accent)
    dragging = border(accent, accent)
    style.element_create("DropField.border", "image", idle, ("disabled", idle),
                         ("alternate", dragging), ("focus", focused), border=2 * unit, sticky="nsew")
    style.layout("DropField.TLabel", [
        ("DropField.border", {"sticky": "nsew", "children": [
            ("Label.padding", {"sticky": "nsew", "children": [("Label.label", {"sticky": "nsew"})]})
        ]})
    ])
    style.configure("DropField.TLabel", background=background, foreground=foreground, padding=(10, 8))
    style.map("DropField.TLabel", foreground=[("disabled", outline), ("alternate", selected_text)],
              background=[("disabled", background), ("alternate", accent)])
    return idle, focused, dragging  # Tk styles reference images by name.


class DropField(ttk.Label):
    def __init__(self, parent, text, browse, tooltips, tip):
        super().__init__(parent, text=text, style="DropField.TLabel", anchor="center", compound="top",
                         justify="center", takefocus=True, cursor="hand2")
        self.tooltips = tooltips
        tooltips.attach(self, tip)

        def choose(event):
            if self.instate(["!disabled"]):
                self.focus_set()
                tooltips.hide()
                browse()
            return "break"

        for sequence in ("<Button-1>", "<Return>", "<KP_Enter>", "<space>"):
            self.bind(sequence, choose)

    def drag_over(self, event):
        if self.instate(["disabled"]):
            self.state(["!alternate"])
            return "refuse_drop"
        self.tooltips.hide()
        self.state(["alternate"])
        return "copy"

    def drag_leave(self, event):
        self.state(["!alternate"])
