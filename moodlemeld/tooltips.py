"""Short, non-interactive help for the controls in a Tk window."""

import tkinter as tk


class Tooltips:
    def __init__(self, window):
        self.window = window
        self.owner = None
        self.timer = None
        self.popup = None

    def attach(self, widget, text):
        widget.bind("<Enter>", lambda event: self.schedule(widget, text, at_pointer=True), add="+")
        widget.bind("<FocusIn>", lambda event: self.schedule(widget, text), add="+")
        for event in ("<Leave>", "<FocusOut>", "<ButtonPress>", "<KeyPress>", "<Destroy>"):
            widget.bind(event, self.dismiss_event, add="+")

    def attach_menu(self, menu, descriptions):
        def selected(event):
            index = menu.index("active")
            if index is None:
                self.hide()
            else:
                self.schedule(menu, descriptions[index], at_pointer=True)

        menu.bind("<<MenuSelect>>", selected, add="+")
        for event in ("<Unmap>", "<Destroy>"):
            menu.bind(event, self.dismiss_event, add="+")

    def dismiss_event(self, event):
        if event.widget is self.owner:
            self.hide()

    def hide(self):
        if self.timer is not None:
            self.window.after_cancel(self.timer)
            self.timer = None
        if self.popup is not None:
            self.popup.destroy()
            self.popup = None
        self.owner = None

    def schedule(self, widget, text, at_pointer=False):
        self.hide()
        self.owner = widget
        self.timer = self.window.after(600, lambda: self.show(widget, text, at_pointer))

    def show(self, widget, text, at_pointer):
        self.timer = None
        # Windows displays a native popup menu without mapping its Tk window.
        if isinstance(widget, tk.Menu):
            visible = widget.index("active") is not None and widget.master.winfo_viewable()
        else:
            visible = widget.winfo_viewable()
        if not visible:
            return
        popup = self.popup = tk.Toplevel(self.window)
        popup.withdraw()
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        tk.Label(popup, text=text() if callable(text) else text,
                 background="#fffbe8", foreground="#17202a", relief="solid",
                 borderwidth=1, padx=6, pady=4, justify="left", wraplength=285).pack()
        popup.update_idletasks()
        if at_pointer:
            x, y = widget.winfo_pointerxy()
            x += 12
            y += 18
        else:
            x = widget.winfo_rootx() + 5
            y = widget.winfo_rooty() + widget.winfo_height() + 3
        x = max(0, min(x, widget.winfo_screenwidth() - popup.winfo_reqwidth()))
        if y + popup.winfo_reqheight() > widget.winfo_screenheight():
            y = max(0, widget.winfo_rooty() - popup.winfo_reqheight() - 3)
        popup.geometry(f"+{x}+{y}")
        popup.deiconify()
