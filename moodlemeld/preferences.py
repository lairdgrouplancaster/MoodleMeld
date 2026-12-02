"""User preferences for warnings about PDFs that may be slow to mark."""

from dataclasses import asdict, dataclass
import json
import os
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile


@dataclass(frozen=True)
class WarningThresholds:
    size_mib: float = 10
    first_page_annotations: int = 5

    def __post_init__(self):
        if type(self.size_mib) not in (int, float) or not 0 < self.size_mib <= sys.float_info.max:
            raise ValueError("Enter a positive, finite file size in MiB.")
        if type(self.first_page_annotations) is not int or self.first_page_annotations < 0:
            raise ValueError("Enter a whole number of annotations, zero or greater.")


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
        return WarningThresholds(size_mib=data["size_mib"], first_page_annotations=data["first_page_annotations"])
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
    from .tooltips import Tooltips

    class WarningPreferences(simpledialog.Dialog):
        def body(self, frame):
            self.tips = Tooltips(self)
            ttk.Label(frame, text="Warn when a submitted PDF exceeds either threshold.").grid(
                row=0, column=0, columnspan=2, sticky="w", padx=8, pady=(8, 10))
            ttk.Label(frame, text="File size (MiB)").grid(row=1, column=0, sticky="w", padx=8)
            self.size = ttk.Entry(frame, width=10)
            self.size.grid(row=1, column=1, sticky="e", padx=8, pady=3)
            self.size.insert(0, str(current.size_mib).removesuffix(".0"))
            self.size.selection_range(0, "end")
            self.tips.attach(self.size, "Warn if a submitted PDF is larger than this size in mebibytes.")
            ttk.Label(frame, text="Annotations on the first page").grid(row=2, column=0, sticky="w", padx=8)
            self.annotations = ttk.Entry(frame, width=10)
            self.annotations.grid(row=2, column=1, sticky="e", padx=8, pady=3)
            self.annotations.insert(0, str(current.first_page_annotations))
            self.tips.attach(self.annotations, "Set to zero to warn about any annotation on the first page.")
            return self.size

        def buttonbox(self):
            actions = ttk.Frame(self, padding=(12, 8))
            actions.pack(fill="x")
            save = ttk.Button(actions, text="Save", command=self.ok, default="active")
            save.pack(side="right")
            self.tips.attach(save, "Save these thresholds for future melds.")
            cancel = ttk.Button(actions, text="Cancel", command=self.cancel)
            cancel.pack(side="right", padx=(0, 6))
            self.tips.attach(cancel, "Close without saving changes.")
            self.bind("<Return>", self.ok)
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
                settings = WarningThresholds(size, annotations)
                save_thresholds(settings)
            except (OSError, ValueError) as exc:
                messagebox.showerror(self.title(), str(exc), parent=self)
                return False
            self.result = settings
            return True

        def destroy(self):
            self.tips.hide()
            super().destroy()

    return WarningPreferences(parent, title="Preferences").result
