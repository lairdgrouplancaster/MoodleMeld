"""Desktop and file-type icons for the marking window."""

from pathlib import Path
import sys
import tkinter as tk

from PIL import Image, ImageDraw, ImageTk


def set_windows_app_id() -> None:
    """Give Windows a stable taskbar identity before creating the Tk window."""
    if sys.platform == "win32":
        import ctypes

        set_id = ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID
        set_id.argtypes = [ctypes.c_wchar_p]
        set_id("MoodleMeld.Desktop")


def set_window_icon(root: tk.Tk) -> None:
    artwork = Path(__file__).resolve().parent.parent / "MoodleMeld.ico"
    if sys.platform == "win32":
        # The single-file Windows build already embeds the multi-size icon.
        source = sys.executable if getattr(sys, "frozen", False) else str(artwork)
        root.iconbitmap(default=source)
        root.iconbitmap(source)
    elif artwork.is_file():
        with Image.open(artwork) as icon:
            root.iconphoto(True, ImageTk.PhotoImage(icon, master=root))


def file_type_icons(root: tk.Tk) -> dict[str, ImageTk.PhotoImage]:
    """Draw at high resolution, then size to the UI's display scale."""
    size = round(root.winfo_fpixels("15p"))
    icons = {}
    for kind in ("folder", "zip", "pdf"):
        # The transparent space at the right separates the icon from the filename.
        image = Image.new("RGBA", (112, 96))
        pen = ImageDraw.Draw(image)
        if kind == "folder":
            pen.polygon([(5, 18), (37, 18), (47, 28), (85, 28), (85, 74), (5, 74)], fill="#9b691c")
            pen.rounded_rectangle((5, 34, 91, 78), radius=6, fill="#f3bf52", outline="#a97824", width=4)
        else:
            edge = "#a74137" if kind == "pdf" else "#48627b"
            paper = [(16, 5), (58, 5), (78, 25), (78, 89), (16, 89)]
            pen.polygon(paper, fill="#fffdfa" if kind == "pdf" else "#edf3fa")
            pen.line(paper + [paper[0]], fill=edge, width=5, joint="curve")
            pen.line([(58, 5), (58, 25), (78, 25)], fill=edge, width=4)
            if kind == "pdf":
                pen.rounded_rectangle((9, 43, 69, 72), radius=3, fill="#b64a41")
                # A text-line motif stays legible at toolbar sizes.
                pen.line((20, 53, 57, 53), fill="white", width=4)
                pen.line((20, 63, 46, 63), fill="white", width=4)
            else:
                for i in range(7):
                    x = 33 + 6 * (i % 2)
                    y = 9 + 7 * i
                    pen.rectangle((x, y, x + 7, y + 6), fill=edge)
                pen.rounded_rectangle((31, 58, 49, 76), radius=4, outline=edge, width=5)
        scaled = image.resize((round(size * 112 / 96), size), Image.Resampling.LANCZOS)
        icons[kind] = ImageTk.PhotoImage(scaled, master=root)
    return icons
