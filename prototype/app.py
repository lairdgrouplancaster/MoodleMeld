"""Desktop interface for creating and checking MoodleMeld marking packets."""

from collections import deque
from concurrent.futures import ThreadPoolExecutor
import math
import os
from pathlib import Path
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pymupdf
from PIL import Image, ImageTk

from prototype.icons import file_type_icons, set_window_icon, set_windows_app_id
from prototype.tooltips import Tooltips
from prototype.warning_dialog import WarningDialog
from prototype.workflow import export_packet, identity_warnings, inspect_packet, meld, scan_submissions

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


def next_feedback_folder(parent, stem):
    name = f"{stem} feedback"
    destination = parent / name
    suffix = 2
    while destination.exists():
        destination = parent / f"{name} ({suffix})"
        suffix += 1
    return destination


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


class App:
    def __init__(self, root, drops_enabled):
        self.root = root
        self.drops_enabled = drops_enabled
        self.source = None
        self.pdf = None
        self.tooltips = Tooltips(root)
        self.file_icons = file_type_icons(root)
        self.show_student_names = tk.BooleanVar(root, False)
        self.show_student_numbers = tk.BooleanVar(root, True)
        self.annotation_only = tk.BooleanVar(root, False)
        self.show_marker_initials = tk.BooleanVar(root, False)
        self.marker_initials = tk.StringVar(root)
        self.zip_feedback = tk.BooleanVar(root, True)
        self.executor = ThreadPoolExecutor(max_workers=1)
        self.busy = False
        self.questions = []
        self.buttons = []
        root.title("MoodleMeld")
        root.minsize(590, 390)
        root.geometry("760x450")
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.columnconfigure((0, 1), weight=1, uniform="panes")
        root.rowconfigure(0, weight=1)

        left = ttk.LabelFrame(root, text="Meld submissions", padding=12)
        right = ttk.LabelFrame(root, text="Unmeld a marked PDF", padding=12)
        left.grid(row=0, column=0, padx=(14, 6), pady=(14, 6), sticky="nsew")
        right.grid(row=0, column=1, padx=(6, 14), pady=(14, 6), sticky="nsew")
        left.columnconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)
        left.rowconfigure(3, weight=1)
        right.rowconfigure(3, weight=1)
        verb = "Drop or choose" if drops_enabled else "Choose"
        ttk.Style(root).configure("Drop.TButton", anchor="center", justify="center", wraplength=235, padding=(6, 14))
        self.source_zone = self.button(left, f"{verb} a folder or ZIP", self.choose_source,
                                       "Select the Moodle submissions to combine.", style="Drop.TButton")
        self.source_menu = tk.Menu(self.source_zone, tearoff=False)
        self.source_menu.add_command(label="Folder…", command=self.pick_folder)
        self.source_menu.add_command(label="ZIP file…", command=self.pick_zip)
        self.tooltips.attach_menu(self.source_menu, ("Browse for an extracted submissions folder.",
                                                    "Browse for a Moodle submissions ZIP."))
        self.source_zone.grid(row=0, column=0, sticky="nsew")
        self.pdf_zone = self.button(right, f"{verb} a marked PDF", self.pick_pdf,
                                    "Select the saved marking PDF to unmeld.", style="Drop.TButton")
        self.pdf_zone.grid(row=0, column=0, sticky="nsew")
        zone_height = max(self.source_zone.winfo_reqheight(), self.pdf_zone.winfo_reqheight())
        for pane in (left, right):
            pane.rowconfigure(0, minsize=zone_height)
        meld_options = ttk.Frame(left)
        meld_options.grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.checkbutton(meld_options, "Show student names", self.show_student_names,
                         "Print names from the Moodle folders on the index, submissions and marking sheets.").grid(
            row=0, column=0, sticky="w")
        self.checkbutton(meld_options, "Show student numbers", self.show_student_numbers,
                         "Print the Moodle participant number from each submission folder.").grid(
            row=1, column=0, sticky="w")
        self.checkbutton(meld_options, "Annotation-only marking", self.annotation_only,
                         "Create a PDF for annotations only, without questions or marking sheets.",
                         command=self.update_marking_mode).grid(row=2, column=0, sticky="w")

        return_options = ttk.Frame(right)
        return_options.grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.checkbutton(return_options, "Show marker initials", self.show_marker_initials,
                         "Print your initials beside the total, or on the first page for annotation-only marking.",
                         command=self.update_initials_state).grid(row=0, column=0, sticky="w")
        self.initials_entry = ttk.Entry(return_options, width=8, textvariable=self.marker_initials)
        self.initials_entry.grid(row=0, column=1, sticky="w", padx=(6, 0))
        self.tooltips.attach(self.initials_entry, "Enter the initials to print on each returned PDF.")
        self.update_initials_state()
        self.checkbutton(return_options, "Zip unmelded folder", self.zip_feedback,
                         "Also create Feedback.zip for uploading to Moodle.").grid(row=1, column=0, columnspan=2, sticky="w")

        ttk.Label(right, text="Save the PDF with your annotations and any scores before unmelding.",
                  wraplength=240).grid(row=2, column=0, sticky="w", pady=(12, 0))
        self.questions_heading = ttk.Label(left, text="Questions", font=("TkDefaultFont", 11, "bold"))
        self.questions_heading.grid(row=2, column=0, sticky="w", pady=(12, 0))
        self.list_frame, self.list_rows, self.question_canvas = scrolling_rows(
            left, 120, self.tooltips, "Scroll through the questions.")
        self.list_frame.grid(row=3, column=0, sticky="nsew", pady=(4, 8))
        self.list_rows.columnconfigure(0, weight=1)
        ttk.Label(self.list_rows, text="Name").grid(row=0, column=0, sticky="w")
        ttk.Label(self.list_rows, text="Maximum").grid(row=0, column=1, sticky="w", padx=4)
        self.add_button = self.button(self.list_rows, "+", self.add_question, "Add a question to the marking sheet.", width=2)
        self.add_question("Q1", "10")
        self.add_question("Q2", "5")
        self.button(left, "Meld…", self.start_meld, "Combine the submissions into one PDF for marking.").grid(
            row=4, column=0, sticky="ew")
        self.button(right, "Unmeld…", self.start_unmeld, "Return each student's PDFs and export any scores.").grid(
            row=4, column=0, sticky="ew")
        self.status = tk.StringVar()
        self.output_folder = None
        self.details = ()
        self.details_summary = ""
        footer = ttk.Frame(root)
        footer.grid(row=1, column=0, columnspan=2, sticky="ew", padx=14, pady=(0, 8))
        footer.columnconfigure(0, weight=1)
        ttk.Label(footer, textvariable=self.status, anchor="w", wraplength=330).grid(
            row=0, column=0, sticky="ew")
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
        enabled = self.show_marker_initials.get() and not self.busy
        self.initials_entry.state(["!disabled" if enabled else "disabled"])

    def update_marking_mode(self):
        for widget in (self.questions_heading, self.list_frame):
            if self.annotation_only.get():
                widget.grid_remove()
            else:
                widget.grid()

    def register_drop(self, widget, is_source):
        widget.drop_target_register(DND_FILES)
        widget.dnd_bind("<<Drop>>", lambda event: self.dropped(event, is_source))
        for child in widget.winfo_children():
            if not isinstance(child, tk.Menu):
                self.register_drop(child, is_source)

    def dropped(self, event, is_source):
        if self.busy:
            return "refuse_drop"
        names = self.root.tk.splitlist(event.data)
        if len(names) != 1:
            messagebox.showerror("Choose one item", "Drop one item at a time.", parent=self.root)
            return "refuse_drop"
        self.select(Path(names[0]), is_source)
        return "copy"

    def select(self, path, is_source):
        if is_source and (path.is_dir() or (path.is_file() and path.suffix.lower() == ".zip")):
            self.source = path
            kind = "folder" if path.is_dir() else "zip"
            self.source_zone.configure(text=path.name or str(path), image=self.file_icons[kind], compound="left")
        elif not is_source and path.is_file() and path.suffix.lower() == ".pdf":
            self.pdf = path
            self.pdf_zone.configure(text=path.name, image=self.file_icons["pdf"], compound="left")
        else:
            kind = "a folder or ZIP" if is_source else "a marked PDF"
            messagebox.showerror("Unsupported item", f"Choose {kind}.", parent=self.root)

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
        name = ttk.Entry(self.list_rows, width=13)
        limit = ttk.Entry(self.list_rows, width=8)
        self.tooltips.attach(name, "Name this question on the marking sheet and in the spreadsheet.")
        self.tooltips.attach(limit, "Enter the maximum score for this question.")
        used = {row[0].get().strip() for row in self.questions}
        if label is None:
            index = len(used) + 1
            while f"Q{index}" in used:
                index += 1
            label = f"Q{index}"
        name.insert(0, label)
        limit.insert(0, maximum)
        remove = ttk.Button(self.list_rows, text="Remove", width=8, command=lambda: self.remove_question(name))
        self.tooltips.attach(remove, "Remove this question from the marking sheet.")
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
        if not result:
            raise ValueError("Add at least one question.")
        return result

    def run(self, status, task, completed):
        self.tooltips.hide()
        self.busy = True
        self.update_initials_state()
        self.output_folder = None
        self.folder_button.grid_remove()
        self.details_button.grid_remove()
        self.details = ()
        self.show_progress(status)
        for button in self.buttons:
            button.state(["disabled"])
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
            self.busy = False
            self.update_initials_state()
            for button in self.buttons:
                button.state(["!disabled"])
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
        try:
            if sys.platform == "win32":
                os.startfile(self.output_folder)
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(self.output_folder)])
        except OSError as exc:
            messagebox.showerror("Open output folder", f"{self.output_folder}\n{exc}", parent=self.root)

    def start_meld(self):
        if self.source is None:
            messagebox.showinfo("Meld submissions", "Choose a Moodle folder or ZIP first.", parent=self.root)
            return
        try:
            questions = [] if self.annotation_only.get() else self.get_questions()
        except ValueError as exc:
            messagebox.showerror("Check questions", str(exc), parent=self.root)
            return
        source = self.source
        name = filedialog.asksaveasfilename(
            parent=self.root, title="Save marking PDF", initialdir=source.parent,
            initialfile=f"{source.stem} marking.pdf", defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")],
            confirmoverwrite=True,
        )
        if not name:
            return
        destination = Path(name)
        options = {"show_student_names": self.show_student_names.get(),
                   "show_student_numbers": self.show_student_numbers.get()}
        # The Save dialog has confirmed any existing selection. Capture its state
        # before the background build so a subsequent change can be detected.
        try:
            options["replace_existing"] = destination.stat()
        except FileNotFoundError:
            pass
        except OSError as exc:
            messagebox.showerror("Save marking PDF", str(exc), parent=self.root)
            return
        previous = destination if "replace_existing" in options else None
        self.run("Finding submissions…", lambda progress: scan_submissions(source, previous_output=previous),
                 lambda plan: self.review_submissions(source, questions, destination, options, plan))

    def review_submissions(self, source, questions, destination, options, plan):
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
        if not count:
            self.warnings_dialog(summary, plan.details)
            self.status.set("No submissions to meld.")
            return
        if plan.skipped_folders or plan.omitted_files:
            if not self.warnings_dialog(summary, plan.details, f"Meld {counted(count, 'submission')}"):
                self.status.set("Meld cancelled.")
                return
        self.run("Creating marking PDF…",
                 lambda progress: meld(source, questions, destination, plan=plan, progress=progress, **options),
                 lambda result: self.finished(f"Marking PDF saved for {counted(count, 'submission')}.",
                                              destination.parent, plan.details))

    def start_unmeld(self):
        initials = self.marker_initials.get().strip() if self.show_marker_initials.get() else ""
        if self.show_marker_initials.get() and not initials:
            messagebox.showerror("Marker initials", "Enter your initials or untick “Show marker initials”.", parent=self.root)
            self.initials_entry.focus_set()
            return
        if self.pdf is None:
            self.pick_pdf()
        if self.pdf is not None:
            pdf = self.pdf
            zip_feedback = self.zip_feedback.get()
            self.run("Checking the marked PDF…", lambda progress: inspect_packet(pdf, progress=progress),
                     lambda packet: self.review(pdf, packet, initials, zip_feedback))

    def review(self, pdf, packet, initials, zip_feedback):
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
        parent = filedialog.askdirectory(
            parent=self.root, title="Choose where to create the feedback folder", initialdir=pdf.parent
        )
        if parent:
            destination = next_feedback_folder(Path(parent), pdf.stem)
            details = identity_warnings(s.folder for s in packet.students)
            self.run("Saving feedback…",
                     lambda progress: export_packet(pdf, packet, scores, destination,
                                                    marker_initials=initials, zip_feedback=zip_feedback,
                                                    progress=progress),
                     lambda result: self.finished(f"Feedback saved for {counted(len(packet.students), 'submission')}.",
                                                  destination, details))

    def finished(self, summary, folder, details):
        self.status.set(summary)
        self.output_folder = folder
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
