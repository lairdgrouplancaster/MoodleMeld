"""Prepare the student's saved marking sheet for attachment to their feedback."""

from html import escape

import pymupdf

from .marking_layout import MARKING_PROMPT, total_top
from .marks import format_mark, sum_marks


_WIDTH = 595.0
_TEAL = (0.04, 0.37, 0.36)
_INK = (0.10, 0.17, 0.23)


def _confirm_fields(sheet, student, scores):
    """Update the original boxes before making their values permanent."""
    page = sheet[0]
    names = {f"mm_{student.sid}_q{i}": value for i, value in enumerate(scores, 1)}
    found = []
    feedback = None
    feedback_widget = None
    note_areas = [annot.rect for annot in page.annots() or ()]
    obscured = False
    for widget in page.widgets() or ():
        name = widget.field_name
        if name == f"mm_{student.sid}_feedback" and widget.field_type == pymupdf.PDF_WIDGET_TYPE_TEXT:
            # An explicitly cleared field can still have a stale appearance.
            # If the editor retained only an appearance, preserve it by baking.
            field = pymupdf._as_pdf_document(sheet).pdf_load_object(widget.xref)
            if field.pdf_dict_gets_inheritable("V").pdf_is_string():
                feedback_widget = widget
            continue
        if name not in names or widget.field_type != pymupdf.PDF_WIDGET_TYPE_TEXT:
            continue
        value = format_mark(names[name])
        widget.field_value = value
        # Long fractional marks should also fit the original entry box.
        width_at_one_point = pymupdf.get_text_length(value, fontsize=1)
        widget.text_fontsize = min(14, max(1, widget.rect.width - 4) / width_at_one_point)
        widget.update()
        found.append(name)
        obscured |= any(widget.rect.intersects(rect) for rect in note_areas)
    if feedback_widget:
        # A scrolling field's appearance may show only part of the saved
        # value. Remove it before baking and lay out the full value instead.
        if feedback_widget.field_value:
            feedback = feedback_widget.rect, feedback_widget.field_value
        if feedback_widget.border_color and feedback_widget.border_width:
            page.draw_rect(feedback_widget.rect, color=feedback_widget.border_color,
                           width=feedback_widget.border_width)
        page.delete_widget(feedback_widget)
    # Bake fields only. Keeping notes, ink and popup comments above the page
    # content also keeps the original marker's strokes visible over score boxes.
    sheet.bake(annots=False, widgets=True)
    show_rows = obscured or any(student.issues) or sorted(found) != sorted(names)
    return show_rows, feedback


def _print_feedback(sheet, field_rect, value, sid):
    """Flow the saved text through its original box and any continuation pages."""
    text = value.replace("\r\n", "\n").replace("\r", "\n")
    style = ("body {margin:0; font-family:sans-serif; font-size:11pt; line-height:1.25; "
             "white-space:pre-wrap; overflow-wrap:break-word; color:#192b3b;}")
    story = pymupdf.Story(html=f"<body>{escape(text)}</body>", user_css=style)

    def frame(number, filled):
        if number == 0:
            media = pymupdf.Rect(0, 0, field_rect.width, field_rect.height)
            return media, media + (5, 5, -5, -5), None
        return pymupdf.Rect(0, 0, _WIDTH, 842), pymupdf.Rect(42, 72, 553, 802), None

    with story.write_with_links(frame) as rendered:
        page = sheet[0]
        if rendered[0].get_contents():
            page.show_pdf_page(field_rect, rendered, 0)
        if len(rendered) > 1:
            sheet.insert_pdf(rendered, from_page=1)
            for number in range(1, len(sheet)):
                page = sheet[number]
                page.insert_text((42, 43), "Feedback (continued)", fontname="hebo",
                                 fontsize=16, color=_TEAL)
                page.insert_text((42, 60), f"Submission S{sid:03d}", fontsize=10, color=_INK)


def _remove_entry_instruction(page):
    # This text is part of the editable template only. Limit the operation to
    # the original instruction line, and never apply a marker's pending redactions.
    if page.rotation or any(a.type[0] == pymupdf.PDF_ANNOT_REDACT for a in page.annots() or ()):
        return
    for prompt in (MARKING_PROMPT, "Enter a score for each question, then save the marked PDF."):
        matches = page.search_for(prompt, clip=pymupdf.Rect(35, 170, 557, 217))
        if len(matches) == 1:
            page.add_redact_annot(matches[0], fill=False, cross_out=False)
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                                  graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
            break


def _fit_text(page, rect, text, size):
    css = f"* {{ margin:0; font-family:sans-serif; font-size:{size}pt; color:#192b3b; }}"
    page.insert_htmlbox(rect, escape(text), css=css)


def _total_panel(panel, student, questions, scores, marker_initials):
    page = panel.new_page(width=_WIDTH, height=66)
    page.draw_rect(page.rect, color=None, fill=(1, 1, 1))
    page.draw_line((42, 2), (553, 2), color=_TEAL, width=1.3)
    total = format_mark(sum_marks(scores))
    maximum = format_mark(sum_marks(limit for _, limit in questions))
    page.insert_text((42, 23), "Total", fontname="hebo", fontsize=15, color=_TEAL)
    mark_right = 348 if marker_initials else 553
    _fit_text(page, (94, 7, mark_right, 31), f"{total} / {maximum}", 15)
    if marker_initials:
        _fit_text(page, (361, 9, 553, 31), f"Marked by {marker_initials}", 11)
    _fit_text(page, (42, 32, 553, 62), f"Submission S{student.sid:03d}  ·  {student.folder}", 10)


def _reviewed_marks_panel(panel, questions, scores):
    page = panel.new_page(width=_WIDTH, height=36 + 25 * len(questions))
    page.insert_text((42, 23), "Final marks", fontname="hebo", fontsize=15, color=_TEAL)
    for number, ((label, limit), mark) in enumerate(zip(questions, scores)):
        y = 32 + number * 25
        _fit_text(page, (43, y, 353, y + 22), label, 11)
        _fit_text(page, (363, y, 553, y + 22),
                  f"{format_mark(mark)} / {format_mark(limit)}", 11)
        page.draw_line((42, y + 23), (553, y + 23), color=(0.8, 0.85, 0.85), width=0.5)


def _blank_below_rubric(page, top, height):
    rect = pymupdf.Rect(0, top, page.rect.width, top + height)
    if not page.rect.contains(rect):
        return False
    if any(rect.intersects(annot.rect) for annot in page.annots() or ()):
        return False
    pix = page.get_pixmap(clip=rect, colorspace=pymupdf.csGRAY, alpha=False, annots=True)
    return min(pix.samples, default=255) >= 254


def _place_results(page, panel, top):
    """Use blank space below the original rubric, or add space clear of any notes."""
    rotation = page.rotation
    width, old_height = page.rect.width, page.rect.height
    height = panel[0].rect.height * width / _WIDTH
    standard = (rotation == 0 and abs(width - _WIDTH) < 1 and abs(old_height - 842) < 1)
    if not (standard and _blank_below_rubric(page, top, height)):
        top = old_height
        page.set_rotation(0)
        visible = page.rect * ~page.transformation_matrix
        units = visible.height / page.rect.height
        # The displayed bottom edge depends on the page's PDF rotation.
        bottom = {0: (0, -1, 0, 0), 90: (0, 0, 1, 0),
                  180: (0, 0, 0, 1), 270: (-1, 0, 0, 0)}[rotation]
        visible += tuple(value * height * units for value in bottom)
        page.set_mediabox(visible)
        page.set_rotation(rotation)
    target = pymupdf.Rect(0, top, width, top + height) * page.derotation_matrix
    page.set_rotation(0)
    page.show_pdf_page(target, panel, rotate=rotation)
    page.set_rotation(rotation)
    return top + height


def add_marker_footer(page, marker_initials):
    """Add space for the marker's initials below the first annotated page."""
    with pymupdf.open() as panel:
        footer = panel.new_page(width=_WIDTH, height=22)
        _fit_text(footer, (8, 3, _WIDTH - 8, 20), f"Marked by {marker_initials}", 10)
        _place_results(page, panel, page.rect.height)


def make_feedback_sheet(source, student, questions, scores, *, marker_initials=""):
    """Return the student's marking sheet, including any feedback continuation pages."""
    sheet = pymupdf.open()
    try:
        sheet.insert_pdf(source, from_page=student.grade_page, to_page=student.grade_page,
                         links=False, annots=True, widgets=True)
        show_rows, feedback = _confirm_fields(sheet, student, scores)
        _remove_entry_instruction(sheet[0])
        if feedback:
            _print_feedback(sheet, *feedback, student.sid)
        with pymupdf.open() as panel:
            _total_panel(panel, student, questions, scores, marker_initials)
            below_total = _place_results(sheet[0], panel, total_top(len(questions)))
        if show_rows:
            with pymupdf.open() as panel:
                _reviewed_marks_panel(panel, questions, scores)
                _place_results(sheet[0], panel, below_total)
        return sheet
    except Exception:
        sheet.close()
        raise
