"""User preferences for submission limits and PDF warnings."""

from dataclasses import asdict, dataclass
import json
import os
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile


DEFAULT_MAX_PDFS_PER_STUDENT = 9


@dataclass(frozen=True)
class WarningThresholds:
    size_mib: float = 10
    first_page_annotations: int = 5
    max_pdfs_per_student: int = DEFAULT_MAX_PDFS_PER_STUDENT

    def __post_init__(self):
        if type(self.size_mib) not in (int, float) or not 0 < self.size_mib <= sys.float_info.max:
            raise ValueError("Enter a positive, finite file size in MiB.")
        if type(self.first_page_annotations) is not int or self.first_page_annotations < 0:
            raise ValueError("Enter a whole number of annotations, zero or greater.")
        if type(self.max_pdfs_per_student) is not int or self.max_pdfs_per_student < 1:
            raise ValueError("Enter a positive whole number for the maximum PDFs per student folder.")


def _settings_path():
    if sys.platform == "win32":
        base = Path(os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME", ""))
        if not base.is_absolute():
            base = Path.home() / ".config"
    return base / "MoodleMeld" / "preferences.json"


def load_thresholds() -> WarningThresholds:
    try:
        data = json.loads(_settings_path().read_text(encoding="utf-8"))
        return WarningThresholds(size_mib=data["size_mib"], first_page_annotations=data["first_page_annotations"],
                                 max_pdfs_per_student=data.get("max_pdfs_per_student", DEFAULT_MAX_PDFS_PER_STUDENT))
    except (OSError, ValueError, TypeError, KeyError):
        return WarningThresholds()


def save_thresholds(thresholds: WarningThresholds) -> None:
    path = _settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with NamedTemporaryFile("w", encoding="utf-8", dir=path.parent, delete=False) as stream:
            temporary = Path(stream.name)
            json.dump(asdict(thresholds), stream, indent=2)
            stream.write("\n")
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def edit_thresholds(parent, current: WarningThresholds) -> WarningThresholds | None:
    # The engine can read settings on systems without a Tk installation.
    from tkinter import messagebox, simpledialog, ttk
    from .licence_dialog import show_licence
    from .tooltips import Tooltips

    class SubmissionPreferences(simpledialog.Dialog):
        def body(self, frame):
            self.tips = Tooltips(self)
            ttk.Label(frame, text="Maximum PDFs per student folder").grid(row=0, column=0, sticky="w", padx=8)
            self.max_pdfs = ttk.Entry(frame, width=10)
            self.max_pdfs.grid(row=0, column=1, sticky="e", padx=8, pady=(8, 3))
            self.max_pdfs.insert(0, str(current.max_pdfs_per_student))
            self.max_pdfs.selection_range(0, "end")
            self.tips.attach(self.max_pdfs, "Meld folders containing up to this many submitted PDFs each.")
            ttk.Separator(frame).grid(row=1, column=0, columnspan=2, sticky="ew", padx=8, pady=(8, 0))
            ttk.Label(frame, text="Warn when a submitted PDF exceeds either threshold.").grid(
                row=2, column=0, columnspan=2, sticky="w", padx=8, pady=(8, 10))
            ttk.Label(frame, text="File size (MiB)").grid(row=3, column=0, sticky="w", padx=8)
            self.size = ttk.Entry(frame, width=10)
            self.size.grid(row=3, column=1, sticky="e", padx=8, pady=3)
            self.size.insert(0, str(current.size_mib).removesuffix(".0"))
            self.tips.attach(self.size, "Warn if a submitted PDF is larger than this size in mebibytes.")
            ttk.Label(frame, text="Annotations on the first page").grid(row=4, column=0, sticky="w", padx=8)
            self.annotations = ttk.Entry(frame, width=10)
            self.annotations.grid(row=4, column=1, sticky="e", padx=8, pady=3)
            self.annotations.insert(0, str(current.first_page_annotations))
            self.tips.attach(self.annotations, "Set to zero to warn about any annotation on the first page.")
            licence = ttk.Button(frame, text="Licences…", command=lambda: show_licence(self))
            licence.grid(row=5, column=0, columnspan=2, sticky="w", padx=8, pady=(12, 0))
            self.tips.attach(licence, "Read licence notices or find the source code for this version.")
            return self.max_pdfs

        def buttonbox(self):
            actions = ttk.Frame(self, padding=(12, 8))
            actions.pack(fill="x")
            save = ttk.Button(actions, text="Save", command=self.ok, default="active")
            save.pack(side="right")
            self.tips.attach(save, "Apply these preferences to this and future melds.")
            cancel = ttk.Button(actions, text="Cancel", command=self.cancel)
            cancel.pack(side="right", padx=(0, 6))
            self.tips.attach(cancel, "Close without saving changes.")
            self.bind("<Return>", lambda event: self.ok() if not isinstance(event.widget, ttk.Button) else None)
            self.bind("<Escape>", self.cancel)

        def validate(self):
            try:
                try:
                    size = float(self.size.get())
                except ValueError:
                    size = 0
                try:
                    annotations = int(self.annotations.get())
                except ValueError:
                    annotations = -1
                try:
                    max_pdfs = int(self.max_pdfs.get())
                except ValueError:
                    max_pdfs = 0
                settings = WarningThresholds(size, annotations, max_pdfs)
                save_thresholds(settings)
            except (OSError, ValueError) as exc:
                messagebox.showerror(self.title(), str(exc), parent=self)
                return False
            self.result = settings
            return True

        def destroy(self):
            self.tips.hide()
            super().destroy()

    return SubmissionPreferences(parent, title="Preferences").result
