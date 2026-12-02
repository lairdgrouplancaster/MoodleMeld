"""Offline licence information and the release's corresponding-source link."""

from pathlib import Path
import re
import tkinter as tk
from tkinter import messagebox, ttk
from tkinter.scrolledtext import ScrolledText
import webbrowser


PROJECT_ROOT = Path(__file__).resolve().parent.parent


def add_help_menu(root):
    menu = tk.Menu(root)
    help_menu = tk.Menu(menu, name="help", tearoff=False)
    help_menu.add_command(label="Licence and source…", command=lambda: show_licence(root))
    if (PROJECT_ROOT / "THIRD-PARTY-NOTICES.txt").is_file():
        help_menu.add_command(label="Third-party notices…", command=lambda: show_licence(root, third_party=True))
    menu.add_cascade(label="Help", menu=help_menu)
    root.configure(menu=menu)


def show_licence(root, third_party=False):
    filename = "THIRD-PARTY-NOTICES.txt" if third_party else "LICENSE"
    version_file = PROJECT_ROOT / "packaging/windows-version.txt"
    try:
        version = re.search(r"StringStruct\('ProductVersion', '([\d.]+)'\)",
                            version_file.read_text(encoding="utf-8")).group(1)
        contents = (PROJECT_ROOT / filename).read_text(encoding="utf-8")
    except (OSError, AttributeError) as error:
        messagebox.showerror("Licence information", f"Could not read the licence information.\n{error}", parent=root)
        return

    title = "Third-party notices" if third_party else "Licence and source"
    window = tk.Toplevel(root)
    window.title(title)
    window.transient(root)
    window.rowconfigure(1, weight=1)
    window.columnconfigure(0, weight=1)
    ttk.Label(window, text=f"MoodleMeld {version} · Copyright © MoodleMeld contributors\n"
              "You may modify and redistribute MoodleMeld under the GNU AGPL version 3 only. "
              "MoodleMeld comes without warranty.",
              padding=10).grid(sticky="w")
    viewer = ScrolledText(window, wrap="word", width=82, height=26)
    viewer.grid(sticky="nsew", padx=10)
    viewer.insert("1.0", contents)
    viewer.configure(state="disabled")

    actions = ttk.Frame(window, padding=10)
    actions.grid(sticky="ew")
    url = f"https://github.com/lairdgrouplancaster/MoodleMeld/releases/tag/v{version}"
    ttk.Button(actions, text="Download source for this version", command=lambda: webbrowser.open(url)).pack(side="left")
    ttk.Button(actions, text="Close", command=window.destroy).pack(side="right")
    window.bind("<Escape>", lambda event: window.destroy())
