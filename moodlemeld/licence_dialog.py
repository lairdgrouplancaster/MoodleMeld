"""Offline licence information and the release's corresponding-source link."""

from pathlib import Path
import re
import tkinter as tk
from tkinter import messagebox, ttk
from tkinter.scrolledtext import ScrolledText
import webbrowser


PROJECT_ROOT = Path(__file__).resolve().parent.parent


def show_licence(root):
    version_file = PROJECT_ROOT / "packaging/windows-version.txt"
    try:
        version = re.search(r"StringStruct\('ProductVersion', '([\d.]+)'\)",
                            version_file.read_text(encoding="utf-8")).group(1)
        documents = {"MoodleMeld licence": (PROJECT_ROOT / "LICENSE").read_text(encoding="utf-8")}
        notices = PROJECT_ROOT / "THIRD-PARTY-NOTICES.txt"
        if notices.is_file():
            documents["Third-party notices"] = notices.read_text(encoding="utf-8")
    except (OSError, AttributeError) as error:
        messagebox.showerror("Licence information", f"Could not read the licence information.\n{error}", parent=root)
        return

    window = tk.Toplevel(root)
    window.title("Licences")
    window.transient(root)
    window.rowconfigure(1, weight=1)
    window.columnconfigure(0, weight=1)
    ttk.Label(window, text="Because MoodleMeld uses third-party software, we are required to include this information.\n\n"
              f"MoodleMeld {version} · Copyright © MoodleMeld contributors\n"
              "You may modify and redistribute MoodleMeld under the GNU AGPL version 3 only. "
              "MoodleMeld comes without warranty.",
              padding=10).grid(sticky="w")
    tabs = ttk.Notebook(window)
    tabs.grid(sticky="nsew", padx=10)
    for title, contents in documents.items():
        page = ttk.Frame(tabs)
        tabs.add(page, text=title)
        viewer = ScrolledText(page, wrap="word", width=82, height=26)
        viewer.pack(fill="both", expand=True)
        viewer.insert("1.0", contents)
        viewer.configure(state="disabled")

    actions = ttk.Frame(window, padding=10)
    actions.grid(sticky="ew")
    url = f"https://github.com/lairdgrouplancaster/MoodleMeld/releases/tag/v{version}"
    ttk.Button(actions, text="Source for this version", command=lambda: webbrowser.open(url)).pack(side="left")
    ttk.Button(actions, text="Close", command=window.destroy).pack(side="right")
    window.bind("<Escape>", lambda event: window.destroy())
    previous_focus = root.focus_get()
    previous_grab = root.grab_current()
    window.wait_visibility()
    window.grab_set()
    tabs.focus_set()
    root.wait_window(window)
    if previous_grab is not None and previous_grab.winfo_exists():
        previous_grab.grab_set()
    if previous_focus is not None and previous_focus.winfo_exists():
        previous_focus.focus_set()
