"""Regenerate the two README images from the sample assignment on Windows."""

import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import tkinter as tk

import pymupdf
from PIL import Image, ImageDraw, ImageFont, ImageGrab

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from moodlemeld.app import App, enable_drops
from moodlemeld.workflow import export_packet, inspect_packet, meld


# Question name, maximum, example score.
QUESTIONS = [
    ("Q1. Apparatus diagram", 4, 4),
    ("Q2. Experimental method", 4, 3),
    ("Q3. Observations", 2, 2),
]
SAMPLE = ROOT / "docs/samples/Sample data.zip"
BELL_PDF = "Telephone experiment.pdf"
FEEDBACK = ("Clear diagram and a careful record of what Watson heard. "
            "Explain how the liquid transmitter changes the current.")


def mark_example(packet, marked, bell):
    red = (.73, .06, .11)
    with pymupdf.open(packet) as doc:
        page = doc[bell.files[BELL_PDF][0]]
        tick = [(472, 194), (477, 197), (483, 207), (488, 199), (498, 186), (509, 175)]
        arrow = [(375, 348), (352, 352), (328, 352), (303, 346), (279, 334), (260, 319)]
        for strokes, width in [([tick], 3.2), ([arrow, [(263, 331), (259, 319), (274, 320)]], 2.1)]:
            ink = page.add_ink_annot(strokes)
            ink.set_colors(stroke=red)
            ink.set_border(width=width)
            ink.update()
        page.add_freetext_annot(pymupdf.Rect(377, 322, 568, 380), "How does the liquid\nchange the current?",
                                fontsize=17, text_color=red)
        for page in doc:
            for field in page.widgets() or ():
                _, sid, key = field.field_name.split("_")
                if key == "feedback":
                    field.field_value = FEEDBACK if sid == str(bell.sid) else ""
                else:
                    field.field_value = str(QUESTIONS[int(key.removeprefix("q")) - 1][2])
                field.update()
        doc.save(marked)


def page_image(path, page_number, width, crop_height=None):
    with pymupdf.open(path) as doc:
        page = doc[page_number]
        clip = page.rect
        if crop_height is not None:
            clip.y1 = crop_height
        pix = page.get_pixmap(dpi=144, clip=clip, colorspace=pymupdf.csRGB, alpha=False)
        image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    return image.resize((width, round(width * image.height / image.width)), Image.Resampling.LANCZOS)


def workflow_image(packet, marked, bell_page, returned):
    width, pad, gap, heading = 1000, 32, 30, 55
    cover = page_image(packet, 0, width, crop_height=222.5)
    bell = page_image(marked, bell_page, width)
    sheet = page_image(returned, -1, width)
    height = heading + bell.height
    sheet_y = heading + cover.height + gap
    sheet = sheet.crop((0, 0, width, height - sheet_y - heading))
    canvas = Image.new("RGB", (2 * (width + pad) + gap, height + 2 * pad), "#eff3f4")
    draw = ImageDraw.Draw(canvas)
    font = ImageFont.truetype(str(Path(os.environ["WINDIR"]) / "Fonts/segoeuib.ttf"), 34)
    for x, y, title, image in [(pad, pad, "Melded cover", cover),
                               (pad + width + gap, pad, "Marked submission", bell),
                               (pad, pad + sheet_y, "Returned marksheet", sheet)]:
        draw.text((x, y - 3), title, font=font, fill="#203545")
        top = y + heading
        draw.rectangle((x - 1, top - 1, x + image.width, top + image.height), fill="#b7c3c8")
        canvas.paste(image, (x, top))
    return canvas


def window_image(packet, marked, feedback, student_count):
    root = tk.Tk()
    app = App(root, enable_drops(root))
    try:
        app.select(SAMPLE, True)
        app.show_student_names.set(True)
        for name, _, _ in list(app.questions):
            app.remove_question(name)
        for label, maximum, _ in QUESTIONS:
            app.add_question(label, str(maximum))
        app.show_result(app.meld_result, packet)
        app.select(marked, False)
        app.finished(f"Feedback saved for {student_count} submissions.", app.unmeld_result, feedback, ())
        if not root.winfo_viewable():
            root.wait_visibility()
        root.update()
        return ImageGrab.grab(window=root.winfo_id())
    finally:
        app.close()


def main():
    if sys.platform != "win32":
        raise SystemExit("Run this script in a Windows desktop session to capture the Windows app.")
    with TemporaryDirectory() as tmp:
        work = Path(tmp)
        packet = work / "Sample data marking.pdf"
        marked = work / "Sample data marked.pdf"
        feedback = work / "Sample data marked feedback"
        scheme = [(label, maximum) for label, maximum, _ in QUESTIONS]
        meld(SAMPLE, scheme, packet, show_student_names=True, show_student_numbers=True)
        bell = next(s for s in inspect_packet(packet).students if BELL_PDF in s.files)
        mark_example(packet, marked, bell)
        review = inspect_packet(marked)
        export_packet(marked, review, {s.sid: s.scores for s in review.students}, feedback)
        returned = feedback / "Feedback" / bell.folder / BELL_PDF
        illustration = workflow_image(packet, marked, bell.files[BELL_PDF][0], returned)
        window = window_image(packet, marked, feedback, len(review.students))
        images = ROOT / "docs/images"
        illustration.save(images / "marking-example.jpg", quality=91, subsampling=0, optimize=True)
        window.save(images / "moodlemeld-windows.png")
        print(f"Updated both README screenshots in {images}")


if __name__ == "__main__":
    main()
