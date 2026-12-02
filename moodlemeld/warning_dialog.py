"""Desktop prompts for reviewing submissions and choosing a marked PDF."""

import tkinter as tk
from tkinter import simpledialog, ttk

from .tooltips import Tooltips


class OriginalPDFDialog(simpledialog.Dialog):
    def body(self, frame):
        self.tooltips = Tooltips(self)
        ttk.Label(frame, text="This PDF is unchanged since MoodleMeld created it. "
                  "If you marked a separate copy, choose that PDF to return your feedback.",
                  wraplength=390, justify="left").pack(padx=8, pady=(8, 2))

    def buttonbox(self):
        actions = ttk.Frame(self, padding=(12, 8))
        actions.pack(anchor="e")
        for label, choice, tip in (
            ("Choose marked PDF…", "choose", "Select the copy you saved in your PDF editor."),
            ("Use this file anyway", "continue", "Continue unmelding the original PDF."),
            ("Cancel", "cancel", "Return to the main window."),
        ):
            button = ttk.Button(actions, text=label, command=lambda value=choice: self.finish(value))
            button.pack(side="left", padx=3)
            self.tooltips.attach(button, tip)
            if choice == "choose":
                self.initial_focus = button
                button.configure(default="active")
        self.bind("<Escape>", self.cancel)
        self.bind("<Return>", lambda event: event.widget.invoke() if isinstance(event.widget, ttk.Button)
                  else self.initial_focus.invoke())

    def finish(self, choice):
        self.result = choice
        self.cancel()

    def destroy(self):
        self.tooltips.hide()
        super().destroy()


class WarningDialog(tk.Toplevel):
    def __init__(self, parent, summary, details, continue_label=None):
        super().__init__(parent)
        self.withdraw()
        self.title("Submission details")
        self.transient(parent)
        self.accepted = False
        self.tooltips = Tooltips(self)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        ttk.Label(self, text=summary, wraplength=490, justify="left").grid(
            row=0, column=0, columnspan=2, sticky="ew", padx=14, pady=12)
        body = tk.Text(self, wrap="word", width=62, height=min(15, max(4, 2 * len(details))),
                       font="TkDefaultFont", padx=8, pady=6)
        body.grid(row=1, column=0, sticky="nsew", padx=(14, 0))
        self.tooltips.attach(body, "Select text to copy a folder or filename.")
        bar = ttk.Scrollbar(self, command=body.yview)
        bar.grid(row=1, column=1, sticky="ns", padx=(0, 14))
        self.tooltips.attach(bar, "Scroll through the submission details.")
        body.configure(yscrollcommand=bar.set)
        body.insert("1.0", "\n\n".join(details))
        body.configure(state="disabled")
        actions = ttk.Frame(self)
        actions.grid(row=2, column=0, columnspan=2, sticky="e", padx=14, pady=12)
        dismiss = ttk.Button(actions, text="Cancel" if continue_label else "Close", command=self.destroy)
        dismiss.pack(side="left")
        self.tooltips.attach(dismiss, "Cancel this meld." if continue_label else "Close the details.")
        if continue_label:
            ok = ttk.Button(actions, text=continue_label, command=self.accept)
            ok.pack(side="left", padx=(8, 0))
            self.tooltips.attach(ok, "Create the marking PDF with the included submissions.")
        self.bind("<Escape>", lambda event: self.destroy())
        self.update_idletasks()
        x = max(0, parent.winfo_rootx() + (parent.winfo_width() - self.winfo_reqwidth()) // 2)
        y = max(0, parent.winfo_rooty() + (parent.winfo_height() - self.winfo_reqheight()) // 2)
        self.geometry(f"+{x}+{y}")
        self.deiconify()
        self.wait_visibility()
        self.grab_set()
        dismiss.focus_set()

    def accept(self):
        self.accepted = True
        self.destroy()

    def destroy(self):
        self.tooltips.hide()
        super().destroy()
