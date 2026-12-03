"""Desktop interface for creating and checking MoodleMeld marking packets."""

from collections import deque
from concurrent.futures import ThreadPoolExecutor
import hashlib
import math
import os
from pathlib import Path
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, font, messagebox, ttk

import pymupdf
from PIL import Image, ImageTk

from .drop_field import DropField, configure_drop_fields
from .icons import action_arrows, file_type_icons, set_window_icon, set_windows_app_id
from .licence_dialog import add_help_menu
from .preferences import edit_thresholds, load_thresholds
from .results import results_root, save_result
from .submissions import inspect_submission_pdfs
from .tooltips import Tooltips
from .warning_dialog import OriginalPDFDialog, WarningDialog
from .workflow import export_packet, identity_warnings, inspect_packet, meld, scan_submissions

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    TkinterDnD = None


def score_value(text, maximum):
    try:
        value = float(text.strip())
    except ValueError:
        value = math.nan
    if not math.isfinite(value) or not 0 <= value <= maximum:
        raise ValueError(f"Enter a number from 0 to {maximum:g}.")
    return value


def result_name(stem, suffix):
    # Leave room for our suffix even on filesystems with a 255-byte name limit.
    stem = stem.encode("utf-8")[:255 - len(suffix)].decode("utf-8", errors="ignore").rstrip(" .")
    return (stem or "Assignment") + suffix


def counted(number, noun):
    return f"{number} {noun}" + ("" if number == 1 else "s")


def scrolling_rows(parent, height, tooltips, description):
    frame = ttk.Frame(parent)
    canvas = tk.Canvas(frame, borderwidth=0, highlightthickness=0, height=height, width=160)
    bar = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
    tooltips.attach(bar, description)
    tooltips.attach(canvas, description)
    canvas.configure(yscrollcommand=bar.set)
    canvas.pack(side="left", fill="both", expand=True)
    bar.pack(side="right", fill="y")
    rows = ttk.Frame(canvas)
    window = canvas.create_window(0, 0, window=rows, anchor="nw")
    rows.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>", lambda event: canvas.itemconfigure(window, width=event.width))
    return frame, rows, canvas


class GradeReview(tk.Toplevel):
    def __init__(self, parent, pdf, packet):
        super().__init__(parent)
        self.title("Review marks")
        self.transient(parent)
        self.geometry(f"{min(1020, self.winfo_screenwidth()-50)}x{min(760, self.winfo_screenheight()-100)}")
        self.minsize(580, 370)
        self.tooltips = Tooltips(self)
        self.packet = packet
        self.document = pymupdf.open(pdf)
        self.result = None
        self.pending = [s for s in packet.students if any(s.issues) or None in s.scores]
        self.drafts = {
            s.sid: ["" if value is None else str(value) for value in s.scores]
            for s in self.pending
        }
        self.index = 0
        self.entries = []
        self.after_preview = None
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self.heading = ttk.Label(self, font=("TkDefaultFont", 13, "bold"), wraplength=800)
        self.heading.grid(row=0, column=0, sticky="ew", padx=14, pady=12)

        panels = ttk.Panedwindow(self, orient="horizontal")
        self.tooltips.attach(panels, "Drag the divider to resize the preview.")
        panels.grid(row=1, column=0, sticky="nsew", padx=12)
        paper = ttk.Frame(panels)
        self.canvas = tk.Canvas(paper, bg="#41464b", highlightthickness=0, width=450)
        scrollbar = ttk.Scrollbar(paper, orient="vertical", command=self.canvas.yview)
        self.tooltips.attach(scrollbar, "Scroll the marking sheet.")
        self.tooltips.attach(self.canvas, "Scroll to inspect the saved marking sheet.")
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.canvas.pack(side="left", expand=True, fill="both")
        scrollbar.pack(side="right", fill="y")
        panels.add(paper, weight=3)
        sidebar = ttk.Frame(panels, padding=(14, 0, 0, 0))
        panels.add(sidebar, weight=2)
        ttk.Label(sidebar, text="Confirm the marks against the saved sheet.", wraplength=250).pack(
            anchor="w", pady=(0, 8)
        )
        fields, self.rows, self.rows_canvas = scrolling_rows(sidebar, 240, self.tooltips, "Scroll through the scores.")
        fields.pack(fill="both", expand=True)
        self.rows.columnconfigure(0, weight=1)

        footer = ttk.Frame(self, padding=12)
        footer.grid(row=2, column=0, sticky="ew")
        cancel = ttk.Button(footer, text="Cancel", command=self.destroy)
        cancel.pack(side="left")
        self.tooltips.attach(cancel, "Cancel this export.")
        self.next_button = ttk.Button(footer, command=self.advance)
        self.next_button.pack(side="right")
        self.tooltips.attach(self.next_button, "Accept these scores and continue.")
        self.back = ttk.Button(footer, text="Previous", command=self.previous)
        self.back.pack(side="right", padx=8)
        self.tooltips.attach(self.back, "Review the previous submission.")
        self.canvas.bind("<Configure>", self.queue_preview)
        self.canvas.bind("<MouseWheel>", self.scroll_preview)
        self.bind("<Escape>", lambda event: self.destroy())
        self.show_student()
        self.grab_set()

    def scroll_preview(self, event):
        if event.delta:
            self.canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"

    def queue_preview(self, event=None):
        if self.after_preview is not None:
            self.after_cancel(self.after_preview)
        self.after_preview = self.after(70, self.draw_preview)

    def draw_preview(self):
        self.after_preview = None
        page = self.document[self.pending[self.index].grade_page]
        scale = min(2.0, max(0.1, (self.canvas.winfo_width() - 8) / page.rect.width))
        pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), colorspace=pymupdf.csRGB, alpha=False)
        self.photo = ImageTk.PhotoImage(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
        self.canvas.delete("all")
        self.canvas.create_image(4, 2, anchor="nw", image=self.photo)
        self.canvas.configure(scrollregion=(0, 0, pix.width + 8, pix.height + 4))

    def show_student(self):
        student = self.pending[self.index]
        self.heading.configure(text=f"{student.folder}   ({self.index + 1} of {len(self.pending)})")
        for child in self.rows.winfo_children():
            child.destroy()
        self.entries = []
        first_flagged = None
        for i, (label, maximum) in enumerate(self.packet.questions):
            row = i * 3
            ttk.Label(self.rows, text=f"{label}  /  {maximum:g}", wraplength=240).grid(
                row=row, column=0, sticky="w", pady=(7, 2)
            )
            entry = ttk.Entry(self.rows, width=12)
            self.tooltips.attach(entry, f"Enter the confirmed score from 0 to {maximum:g}.")
            entry.insert(0, self.drafts[student.sid][i])
            entry.grid(row=row + 1, column=0, sticky="w")
            issue = student.issues[i]
            if issue or student.scores[i] is None:
                ttk.Label(self.rows, text=issue or "Score needed", wraplength=240, foreground="#74400b").grid(
                    row=row + 2, column=0, sticky="w", pady=(2, 4)
                )
                if first_flagged is None:
                    first_flagged = entry
            self.entries.append(entry)
        if first_flagged is not None:
            first_flagged.focus_set()
        self.back.configure(state="normal" if self.index else "disabled")
        last = self.index == len(self.pending) - 1
        self.next_button.configure(text="Confirm marks" if last else "Confirm and continue")
        self.canvas.yview_moveto(0)
        self.rows_canvas.yview_moveto(0)
        self.queue_preview()

    def previous(self):
        self.drafts[self.pending[self.index].sid] = [entry.get() for entry in self.entries]
        self.index -= 1
        self.show_student()

    def advance(self):
        for entry, (label, maximum) in zip(self.entries, self.packet.questions):
            try:
                score_value(entry.get(), maximum)
            except ValueError as exc:
                messagebox.showerror("Check mark", f"{label}\n{exc}", parent=self)
                entry.focus_set()
                return
        self.drafts[self.pending[self.index].sid] = [entry.get() for entry in self.entries]
        if self.index + 1 < len(self.pending):
            self.index += 1
            self.show_student()
            return
        self.result = {s.sid: list(s.scores) for s in self.packet.students}
        for sid, values in self.drafts.items():
            self.result[sid] = [
                score_value(text, maximum)
                for text, (_, maximum) in zip(values, self.packet.questions)
            ]
        self.destroy()

    def destroy(self):
        self.tooltips.hide()
        if self.after_preview is not None:
            self.after_cancel(self.after_preview)
        self.document.close()
        super().destroy()


def open_saved_path(path, parent):
    try:
        if sys.platform == "win32":
            os.startfile(path)
        else:
            subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])
    except OSError as exc:
        messagebox.showerror("Open saved output", f"{path}\n{exc}", parent=parent)


def show_filename(widget, path, hint=""):
    """Fit the filename below its icon, preserving both ends when abbreviating."""
    width = widget.winfo_width()
    available = max(1, width - widget.winfo_pixels("18p"))  # Padding and border.
    if path is None:
        if width > 1:
            widget.configure(wraplength=available)
        return
    name = " ".join((path.name or str(path)).splitlines())
    if width > 1:  # Tk reports one pixel until the window has been laid out.
        measure = font.nametofont("TkDefaultFont", root=widget).measure
        if measure(name) > available:
            # A second line can show the full name unless the open hint uses it.
            if not hint:
                for index in range(len(name) - 1, 0, -1):
                    if name[index] == " " and max(measure(name[:index]), measure(name[index + 1:])) <= available:
                        widget.configure(text=name[:index] + "\n" + name[index + 1:])
                        return
            best = "…"
            low, high = 1, len(name) - 1
            while low <= high:
                keep = (low + high) // 2
                candidate = name[:(keep + 1) // 2] + "…" + name[len(name) - keep // 2:]
                if measure(candidate) <= available:
                    best = candidate
                    low = keep + 1
                else:
                    high = keep - 1
            name = best
    text = f"{name}\n{hint}" if hint else name
    if widget.cget("text") != text:
        widget.configure(text=text)


class ResultBox(ttk.Label):
    """A native file drag source for one successfully saved result."""

    def __init__(self, parent, icon, disabled_icon, tooltips, drag_enabled, empty_text):
        super().__init__(parent, text=empty_text, image=(icon, "disabled", disabled_icon),
                         style="Result.TLabel", compound="top", anchor="center",
                         justify="center", padding=(8, 5), relief="solid", borderwidth=1,
                         width=1, takefocus=False)
        self.state(["disabled"])
        self.path = None
        self.empty_text = empty_text
        self.hint = "" if drag_enabled else "Double-click to open"
        tip = "Double-click or press Enter to open."
        if drag_enabled:
            self.drag_source_register(1, DND_FILES)
            self.dnd_bind("<<DragInitCmd>>", self.start_drag)
            tip = "Drag to another folder to copy. " + tip
        tooltips.attach(self, lambda: f"{self.path.name}\n{tip}" if self.path else empty_text)
        self.bind("<Double-Button-1>", self.open_result)
        self.bind("<Return>", self.open_result)
        self.bind("<Configure>", lambda event: self.fit_label())

    def fit_label(self):
        show_filename(self, self.path, self.hint)

    def show(self, path):
        self.path = path.absolute()
        self.state(["!disabled"])
        self.configure(takefocus=True, cursor="hand2", wraplength=0)
        show_filename(self, self.path, self.hint)

    def clear(self):
        self.path = None
        self.state(["disabled"])
        self.configure(text=self.empty_text, takefocus=False, cursor="")
        if self.winfo_width() > 1:
            self.fit_label()

    def start_drag(self, event):
        if self.path is None or not self.path.exists():
            return "refuse_drop"
        # X11 transfers a URI list. Windows and macOS accept native filenames.
        item = self.path.as_uri() if self.tk.call("tk", "windowingsystem") == "x11" else str(self.path)
        return "copy", DND_FILES, (item,)

    def open_result(self, event):
        if self.path is not None:
            open_saved_path(self.path, self.winfo_toplevel())


class App:
    def __init__(self, root, drops_enabled):
        self.root = root
        self.drops_enabled = drops_enabled
        self.source = None
        self.pdf = None
        self.preselected_digest = None
        self.tooltips = Tooltips(root)
        self.file_icons = file_type_icons(root)
        self.show_student_names = tk.BooleanVar(root, False)
        self.show_student_numbers = tk.BooleanVar(root, True)
        self.show_marker_initials = tk.BooleanVar(root, False)
        self.marker_initials = tk.StringVar(root)
        self.zip_feedback = tk.BooleanVar(root, True)
        self.preferences = load_thresholds()
        self.executor = ThreadPoolExecutor(max_workers=1)
        self.busy = False
        self.questions = []
        self.buttons = []
        root.title("MoodleMeld")
        add_help_menu(root)
        display_scale = max(1.0, root.winfo_fpixels("1i") / 96)
        root.minsize(round(664 * display_scale), round(406 * display_scale))
        self.wide_threshold = round(840 * display_scale)
        width = min(round(920 * display_scale), root.winfo_screenwidth() - round(40 * display_scale))
        height = 436 if width >= self.wide_threshold else 525
        root.geometry(f"{width}x{round(height * display_scale)}")
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.columnconfigure((0, 1), weight=1, uniform="panes")
        root.rowconfigure(0, weight=1)

        style = ttk.Style(root)
        style.configure("Pane.TLabelframe.Label", font=("TkDefaultFont", 11, "bold"))
        style.configure("Section.TLabelframe.Label", font=("TkDefaultFont", 10, "bold"))
        self.drop_field_images = configure_drop_fields(root, style)
        style.configure("Result.TLabel", background=style.lookup("DropField.TLabel", "background"))
        style.map("Result.TLabel",
                  background=[("disabled", style.lookup("TFrame", "background") or "#eeeeee")],
                  foreground=[("disabled", style.lookup("TLabel", "foreground", ("disabled",)) or "#767676")])
        style.configure("Action.TButton", anchor="center", padding=(10, 4))
        self.down_arrow, self.right_arrow = action_arrows(root, style.lookup("TButton", "foreground") or "black")
        left = ttk.LabelFrame(root, text="Meld submitted work", labelanchor="n", padding=(14, 8), style="Pane.TLabelframe")
        right = ttk.LabelFrame(root, text="Unmeld marked work", labelanchor="n", padding=(14, 8), style="Pane.TLabelframe")
        left.grid(row=0, column=0, padx=(14, 6), pady=(10, 4), sticky="nsew")
        right.grid(row=0, column=1, padx=(6, 14), pady=(10, 4), sticky="nsew")
        self.source_zone = DropField(
            left, "Drop a folder or ZIP here" if drops_enabled else "Choose a folder or ZIP", self.choose_source, self.tooltips,
            lambda: f"{self.source.name}\nClick or press Enter to choose another folder or ZIP." if self.source and self.source.name else
            "Click or press Enter to choose a Moodle submissions folder or ZIP.")
        self.source_menu = tk.Menu(self.source_zone, tearoff=False)
        self.source_menu.add_command(label="Folder…", command=self.pick_folder)
        self.source_menu.add_command(label="ZIP file…", command=self.pick_zip)
        self.tooltips.attach_menu(self.source_menu, ("Browse for an extracted submissions folder.",
                                                    "Browse for a Moodle submissions ZIP."))
        self.pdf_zone = DropField(
            right, "Drop a marked PDF here" if drops_enabled else "Choose a marked PDF", self.pick_pdf, self.tooltips,
            lambda: f"{self.pdf.name}\nClick or press Enter to choose another marked PDF." if self.pdf else
            "Click or press Enter to choose the saved marking PDF.")
        self.source_zone.bind("<Configure>", lambda event: show_filename(event.widget, self.source))
        self.pdf_zone.bind("<Configure>", lambda event: show_filename(event.widget, self.pdf))
        self.meld_button = self.button(left, "Meld", self.start_meld, "Combine the submissions and save the marking PDF.",
                                       style="Action.TButton")
        self.unmeld_button = self.button(right, "Unmeld", self.start_unmeld, "Return the saved annotations and export any scores.",
                                         style="Action.TButton")
        self.meld_result = ResultBox(left, self.file_icons["pdf"], self.file_icons["pdf_disabled"],
                                     self.tooltips, drops_enabled, "Melded PDF will appear here")
        self.unmeld_result = ResultBox(right, self.file_icons["folder"], self.file_icons["folder_disabled"],
                                       self.tooltips, drops_enabled, "Feedback folder will appear here")
        # Reserve two text lines beneath the icon so all four fields stay aligned.
        line_height = font.nametofont("TkDefaultFont", root=root).metrics("linespace")
        self.zone_height = self.source_zone.winfo_reqheight() + self.file_icons["pdf"].height() + line_height
        for pane in (left, right):
            pane.rowconfigure(0, minsize=self.zone_height)
            pane.rowconfigure(4, weight=1)
        self.wide_layout = None
        self.layout_workflow(width)
        root.bind("<Configure>", lambda event: self.layout_workflow(event.width) if event.widget is root else None, add="+")

        meld_options = ttk.LabelFrame(left, text="Options", style="Section.TLabelframe", padding=(8, 4))
        meld_options.columnconfigure(0, weight=1)
        self.checkbutton(meld_options, "Show names on submissions", self.show_student_names,
                         "Print names from the Moodle folders on the index, submissions and marking sheets.").grid(
            row=0, column=0, sticky="w")
        self.checkbutton(meld_options, "Show ID numbers on submissions", self.show_student_numbers,
                         "Print the Moodle participant number from each submission folder.").grid(
            row=1, column=0, sticky="w")
        preferences_button = self.button(
            meld_options, "Preferences…", self.edit_preferences,
            "Set the maximum PDFs per student folder and the thresholds for PDF warnings.")
        preferences_button.grid(row=2, column=0, sticky="w", pady=(3, 0))

        return_options = ttk.LabelFrame(right, text="Options", style="Section.TLabelframe", padding=(8, 4))
        self.checkbutton(return_options, "Add marker initials to marksheets", self.show_marker_initials,
                         "Print your initials beside the total, or on the first page for annotation-only marking.",
                         command=self.update_initials_state).grid(row=0, column=0, sticky="w")
        self.initials_entry = ttk.Entry(return_options, width=8, textvariable=self.marker_initials)
        self.initials_entry.grid(row=0, column=1, sticky="w", padx=(6, 0))
        self.tooltips.attach(self.initials_entry, "Enter the initials to print on each returned PDF.")
        self.checkbutton(return_options, "Zip unmelded folder", self.zip_feedback,
                         "Also create Feedback.zip for uploading to Moodle.").grid(row=1, column=0, columnspan=2, sticky="w")

        for options in (meld_options, return_options):
            options.rowconfigure(0, minsize=self.initials_entry.winfo_reqheight())
            options.grid(row=3, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
        return_options.rowconfigure(2, minsize=preferences_button.winfo_reqheight() + 3)

        questions = ttk.LabelFrame(left, text="Mark scheme", style="Section.TLabelframe", padding=(8, 4))
        questions.grid(row=4, column=0, columnspan=3, sticky="nsew", pady=(6, 0))
        list_frame, self.list_rows, self.question_canvas = scrolling_rows(
            questions, 120, self.tooltips, "Scroll through the questions.")
        list_frame.pack(fill="both", expand=True)
        self.list_rows.columnconfigure(0, weight=1)
        ttk.Label(self.list_rows, text="Question name").grid(row=0, column=0, sticky="w")
        ttk.Label(self.list_rows, text="Marks").grid(row=0, column=1, sticky="w", padx=4)
        self.add_button = self.button(self.list_rows, "+", self.add_question, "Add a question to the marking sheet.", width=2)
        self.add_question("Q1", "10")
        self.add_question("Q2", "5")
        self.meld_sections = (meld_options, questions)
        self.unmeld_options = return_options
        self.update_section_states()
        self.status = tk.StringVar()
        self.status_box = None
        self.output_folder = None
        self.details = ()
        self.details_summary = ""
        footer = ttk.Frame(root)
        footer.grid(row=1, column=0, columnspan=2, sticky="ew", padx=14, pady=(0, 6))
        footer.columnconfigure(0, weight=1)
        status_label = ttk.Label(footer, textvariable=self.status, anchor="w", wraplength=330)
        status_label.grid(row=0, column=0, sticky="ew")
        status_label.bind("<Configure>", lambda event: status_label.configure(wraplength=max(1, event.width)))
        self.details_button = ttk.Button(footer, text="View details", command=self.show_details)
        self.tooltips.attach(self.details_button, "Show the submission warnings for this operation.")
        self.details_button.grid(row=0, column=1, padx=4)
        self.details_button.grid_remove()
        self.folder_button = ttk.Button(footer, text="Open output folder", command=self.open_output_folder)
        self.tooltips.attach(self.folder_button, "Open the folder containing the saved output.")
        self.folder_button.grid(row=0, column=2)
        self.folder_button.grid_remove()
        self.progress_bar = ttk.Progressbar(footer)
        self.progress_bar.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(4, 0))
        self.progress_bar.grid_remove()
        self.indeterminate = False
        if self.drops_enabled:
            self.register_drop(left, True)
            self.register_drop(right, False)
        root_dir = results_root()
        self.marking_dir = root_dir / "Marking"
        self.feedback_dir = root_dir / "Feedback"

    def layout_workflow(self, width):
        wide = width >= self.wide_threshold
        if wide == self.wide_layout:
            return
        self.wide_layout = wide
        for zone, action, result in ((self.source_zone, self.meld_button, self.meld_result),
                                     (self.pdf_zone, self.unmeld_button, self.unmeld_result)):
            pane = zone.master
            pane.columnconfigure(0, weight=1, uniform="fields" if wide else "")
            pane.columnconfigure(2, weight=int(wide), uniform="fields" if wide else "")
            pane.rowconfigure(2, minsize=0 if wide else self.zone_height)
            zone.grid(row=0, column=0, sticky="nsew")
            if wide:
                action.configure(image=self.right_arrow, compound="bottom", width=-8)
                action.grid(row=0, column=1, padx=6, pady=0)
                result.grid(row=0, column=2, sticky="nsew")
            else:
                action.configure(image=self.down_arrow, compound="right", width=-9)
                action.grid(row=1, column=0, padx=0, pady=5)
                result.grid(row=2, column=0, sticky="nsew")

    def button(self, parent, text, command, tip, **options):
        button = ttk.Button(parent, text=text, command=command, **options)
        self.tooltips.attach(button, tip)
        self.buttons.append(button)
        return button

    def checkbutton(self, parent, text, variable, tip, **options):
        button = ttk.Checkbutton(parent, text=text, variable=variable, **options)
        self.tooltips.attach(button, tip)
        self.buttons.append(button)
        return button

    def update_initials_state(self):
        enabled = self.pdf is not None and self.show_marker_initials.get() and not self.busy
        self.initials_entry.state(["!disabled" if enabled else "disabled"])

    def update_section_states(self):
        def set_enabled(widget, enabled):
            if isinstance(widget, ttk.Widget):
                widget.state(["!disabled" if enabled else "disabled"])
            for child in widget.winfo_children():
                set_enabled(child, enabled)

        meld_ready = self.source is not None and not self.busy
        for section in self.meld_sections:
            set_enabled(section, meld_ready)
        self.meld_button.state(["!disabled" if meld_ready else "disabled"])
        unmeld_ready = self.pdf is not None and not self.busy
        set_enabled(self.unmeld_options, unmeld_ready)
        self.unmeld_button.state(["!disabled" if unmeld_ready else "disabled"])
        self.update_initials_state()

    def edit_preferences(self):
        saved = edit_thresholds(self.root, self.preferences)
        if saved is not None:
            self.preferences = saved

    def register_drop(self, widget, is_source):
        widget.drop_target_register(DND_FILES)
        widget.dnd_bind("<<Drop>>", lambda event: self.dropped(event, is_source))
        if isinstance(widget, DropField):
            widget.dnd_bind("<<DropEnter>>", widget.drag_over)
            widget.dnd_bind("<<DropPosition>>", widget.drag_over)
            widget.dnd_bind("<<DropLeave>>", widget.drag_leave)
        for child in widget.winfo_children():
            if not isinstance(child, (tk.Menu, ResultBox)):
                self.register_drop(child, is_source)

    def dropped(self, event, is_source):
        zone = self.source_zone if is_source else self.pdf_zone
        zone.state(["!alternate"])
        if self.busy:
            return "refuse_drop"
        names = self.root.tk.splitlist(event.data)
        if len(names) != 1:
            messagebox.showerror("Choose one item", "Drop one item at a time.", parent=self.root)
            return "refuse_drop"
        return "copy" if self.select(Path(names[0]), is_source) else "refuse_drop"

    def select(self, path, is_source):
        path = path.absolute()
        previous = self.source if is_source else self.pdf
        if is_source and (path.is_dir() or (path.is_file() and path.suffix.lower() == ".zip")):
            self.source = path
            zone = self.source_zone
            kind = "folder" if path.is_dir() else "zip"
        elif not is_source and path.is_file() and path.suffix.lower() == ".pdf":
            self.pdf = path
            self.preselected_digest = None
            zone = self.pdf_zone
            kind = "pdf"
        else:
            kind = "a folder or ZIP" if is_source else "a marked PDF"
            messagebox.showerror("Unsupported item", f"Choose {kind}.", parent=self.root)
            return False
        if previous != path:
            box = self.meld_result if is_source else self.unmeld_result
            box.clear()
            if self.status_box is box:
                self.clear_status()
        zone.configure(image=self.file_icons[kind], wraplength=0)
        show_filename(zone, path)
        self.update_section_states()
        return True

    def choose_source(self):
        self.source_menu.tk_popup(
            self.source_zone.winfo_rootx(), self.source_zone.winfo_rooty() + self.source_zone.winfo_height()
        )

    def pick_folder(self):
        name = filedialog.askdirectory(parent=self.root, title="Choose Moodle submissions")
        if name:
            self.select(Path(name), True)

    def pick_zip(self):
        name = filedialog.askopenfilename(parent=self.root, title="Choose Moodle ZIP", filetypes=[("ZIP files", "*.zip")])
        if name:
            self.select(Path(name), True)

    def pick_pdf(self):
        name = filedialog.askopenfilename(parent=self.root, title="Choose marked PDF", filetypes=[("PDF files", "*.pdf")])
        if name:
            self.select(Path(name), False)

    def add_question(self, label=None, maximum=""):
        name = ttk.Entry(self.list_rows, width=9)
        limit = ttk.Entry(self.list_rows, width=8)
        self.tooltips.attach(name, "Name this question on the marking sheet and in the spreadsheet.")
        self.tooltips.attach(limit, "Enter the number of marks available for this question.")
        used = {row[0].get().strip() for row in self.questions}
        if label is None:
            index = len(used) + 1
            while f"Q{index}" in used:
                index += 1
            label = f"Q{index}"
        name.insert(0, label)
        limit.insert(0, maximum)
        remove = ttk.Button(self.list_rows, text="Remove", width=8, command=lambda: self.remove_question(name))
        self.tooltips.attach(remove, "Remove this question.")
        self.questions.append((name, limit, remove))
        self.layout_questions()
        if not maximum:
            limit.focus_set()
            self.root.after_idle(lambda: self.question_canvas.yview_moveto(1))

    def remove_question(self, name):
        row = next(row for row in self.questions if row[0] is name)
        self.questions.remove(row)
        for widget in row:
            widget.destroy()
        self.layout_questions()
        if not self.questions:
            self.question_canvas.yview_moveto(0)

    def layout_questions(self):
        for i, (name, limit, remove) in enumerate(self.questions, 1):
            name.grid(row=i, column=0, sticky="ew", pady=2)
            limit.grid(row=i, column=1, sticky="ew", padx=4, pady=2)
            remove.grid(row=i, column=2, sticky="w", pady=2)
        self.add_button.grid(row=len(self.questions) + 1, column=0, sticky="w", pady=2)
        self.add_button.lift()

    def get_questions(self):
        result = []
        labels = set()
        for i, (entry, limit, _) in enumerate(self.questions, 1):
            name = entry.get().strip()
            if not name or name.casefold() in labels:
                raise ValueError(f"Give question {i} a unique name.")
            try:
                maximum = float(limit.get())
            except ValueError:
                maximum = math.nan
            if not math.isfinite(maximum) or maximum <= 0:
                raise ValueError(f"Enter a positive maximum for {name}.")
            labels.add(name.casefold())
            result.append((name, maximum))
        return result

    def set_busy(self, busy):
        self.busy = busy
        for control in (self.source_zone, self.pdf_zone):
            control.state(["disabled"] if busy else ["!disabled"])
            control.configure(cursor="" if busy else "hand2")
        self.update_section_states()

    def clear_status(self):
        self.status_box = None
        self.status.set("")
        self.output_folder = None
        self.folder_button.grid_remove()
        self.details_button.grid_remove()
        self.details = ()
        self.details_summary = ""

    def run(self, status, task, completed):
        self.tooltips.hide()
        self.set_busy(True)
        self.clear_status()
        self.show_progress(status)
        # Only the main thread touches Tk. A long packet needs at most one
        # pending display update, even if the worker processes many pages.
        reports = deque(maxlen=1)

        def progress(message, current=None, total=None):
            reports.append((message, current, total))

        future = self.executor.submit(task, progress)

        def poll():
            if reports:
                self.show_progress(*reports.pop())
            if not future.done():
                self.root.after(80, poll)
                return
            self.set_busy(False)
            self.status.set("")
            self.progress_bar.stop()
            self.indeterminate = False
            self.progress_bar.grid_remove()
            try:
                completed(future.result())
            except Exception as exc:
                messagebox.showerror("MoodleMeld", str(exc), parent=self.root)

        self.root.after(80, poll)

    def show_progress(self, message, current=None, total=None):
        self.status.set(message)
        self.progress_bar.grid()
        if total is None:
            if not self.indeterminate:
                self.progress_bar.configure(mode="indeterminate")
                self.progress_bar.start()
                self.indeterminate = True
        else:
            if self.indeterminate:
                self.progress_bar.stop()
                self.indeterminate = False
            self.progress_bar.configure(mode="determinate", maximum=total, value=current)

    def warnings_dialog(self, summary, details, continue_label=None):
        dialog = WarningDialog(self.root, summary, details, continue_label)
        self.root.wait_window(dialog)
        return dialog.accepted

    def show_details(self):
        self.warnings_dialog(self.details_summary, self.details)

    def open_output_folder(self):
        open_saved_path(self.output_folder, self.root)

    def start_meld(self):
        if self.source is None or self.busy:
            return
        try:
            questions = self.get_questions()
        except ValueError as exc:
            messagebox.showerror("Check questions", str(exc), parent=self.root)
            return
        source = self.source
        preferences = self.preferences
        options = {"show_student_names": self.show_student_names.get(),
                   "show_student_numbers": self.show_student_numbers.get(),
                   "max_pdfs_per_student": preferences.max_pdfs_per_student}

        def preflight(progress):
            plan = scan_submissions(source, max_pdfs_per_student=preferences.max_pdfs_per_student)
            warnings = inspect_submission_pdfs(plan, preferences, progress=progress)
            return plan, warnings

        self.run("Finding submissions…", preflight,
                 lambda result: self.review_submissions(source, questions, options, *result))

    def review_submissions(self, source, questions, options, plan, pdf_warnings=()):
        self.status_box = self.meld_result
        count = plan.included_count
        if not plan.total_count:
            self.status.set("No student folders found.")
            messagebox.showinfo("No student folders found", "Choose a Moodle ZIP or folder with one "
                                "subfolder per submission.", parent=self.root)
            return
        summary = (f"{count} of {counted(plan.total_count, 'folder')} "
                   f"{'contains' if plan.total_count == 1 else 'contain'} PDFs.")
        if plan.skipped_folders:
            summary += f" {counted(len(plan.skipped_folders), 'folder')} will be skipped."
        if plan.omitted_files:
            summary += f" {counted(len(plan.omitted_files), 'non-PDF file')} will be omitted."
        details = plan.details + pdf_warnings
        if pdf_warnings:
            summary += (f" {counted(len(pdf_warnings), 'PDF')} may be slow to mark on an iPad. "
                        "You can still include every flagged PDF.")
        if not count:
            self.warnings_dialog(summary, details)
            self.status.set("No submissions to meld.")
            return
        if plan.skipped_folders or plan.omitted_files or pdf_warnings:
            if not self.warnings_dialog(summary, details, f"Meld {counted(count, 'submission')}"):
                self.status.set("Meld cancelled.")
                return
        name = result_name(source.name if source.is_dir() else source.stem, " marking.pdf")

        def build(progress):
            path = save_result(self.marking_dir, name, lambda path: meld(
                source, questions, path, plan=plan, progress=progress, **options))
            with path.open("rb") as generated:
                return path, hashlib.file_digest(generated, "sha256").digest()

        def completed(result):
            path, digest = result
            self.finished(f"Marking PDF saved for {counted(count, 'submission')}.",
                          self.meld_result, path, details)
            self.preselected_digest = digest

        self.run("Creating marking PDF…", build, completed)

    def start_unmeld(self):
        pdf = self.pdf
        if pdf is None or self.busy:
            return
        initials = self.marker_initials.get().strip() if self.show_marker_initials.get() else ""
        if self.show_marker_initials.get() and not initials:
            messagebox.showerror("Marker initials", "Enter your initials or untick “Add marker initials to marksheets”.", parent=self.root)
            self.initials_entry.focus_set()
            return
        zip_feedback = self.zip_feedback.get()
        self.run("Checking the marked PDF…", lambda progress: inspect_packet(pdf, progress=progress),
                 lambda packet: self.review(pdf, packet, initials, zip_feedback))

    def confirm_original_pdf(self):
        return OriginalPDFDialog(self.root, title="Use the original marking PDF?").result or "cancel"

    def review(self, pdf, packet, initials, zip_feedback):
        if self.preselected_digest is not None and self.preselected_digest == packet.digest:
            choice = self.confirm_original_pdf()
            if choice == "choose":
                self.pick_pdf()
            if choice != "continue":
                return
        if not packet.questions:
            scores = {}
        elif any(any(s.issues) or None in s.scores for s in packet.students):
            dialog = GradeReview(self.root, pdf, packet)
            self.root.wait_window(dialog)
            scores = dialog.result
            if scores is None:
                return
        else:
            scores = {s.sid: list(s.scores) for s in packet.students}
        details = identity_warnings(s.folder for s in packet.students)
        name = result_name(pdf.stem, " feedback")

        def export(progress):
            return save_result(self.feedback_dir, name, lambda path: export_packet(
                pdf, packet, scores, path, marker_initials=initials, zip_feedback=zip_feedback, progress=progress))

        self.run("Saving feedback…", export,
                 lambda path: self.finished(f"Feedback saved for {counted(len(packet.students), 'submission')}.",
                                            self.unmeld_result, path, details))

    def show_result(self, box, destination):
        if box is self.meld_result:
            self.select(destination, False)
        box.show(destination)

    def finished(self, summary, box, destination, details):
        self.show_result(box, destination)
        self.status_box = box
        self.status.set(summary)
        self.output_folder = destination.parent if box is self.meld_result else destination
        self.folder_button.grid()
        self.details_summary = summary
        self.details = details
        if details:
            self.details_button.grid()

    def close(self):
        if self.busy:
            messagebox.showinfo("MoodleMeld", "Wait for the current operation to finish.", parent=self.root)
            return
        self.executor.shutdown(wait=False)
        self.tooltips.hide()
        self.root.destroy()


def enable_drops(root):
    if TkinterDnD is None:
        return False
    try:
        TkinterDnD.require(root)
    except RuntimeError:
        # Tcl 8.6 can misresolve absolute paths through a Windows OneDrive
        # junction. Retry the package's chosen library via a relative path.
        paths = root.tk.splitlist(root.tk.call("set", "auto_path"))
        try:
            library = Path(str(paths[-1]))
            if not (library / "pkgIndex.tcl").is_file():
                return False
            relative = Path(os.path.relpath(library)).as_posix()
            root.tk.call("lappend", "auto_path", relative)
            root.tk.call("package", "require", "tkdnd")
        except (OSError, ValueError, tk.TclError):
            return False
    return True


def main():
    set_windows_app_id()
    root = tk.Tk()
    set_window_icon(root)
    App(root, enable_drops(root))
    root.mainloop()


if __name__ == "__main__":
    main()
