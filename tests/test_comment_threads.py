"""Threaded comments on source pages and marksheets survive a complete marking run."""

from zipfile import ZipFile

import pymupdf
import pytest

from moodlemeld.workflow import export_packet, inspect_packet, meld


def add_thread(page, topic):
    root = page.add_highlight_annot(pymupdf.Rect(45, 135, 180, 151))
    root.set_info(title="First marker", content=topic, subject="Evidence")
    # Annotation names are optional. The reply relationship is defined by /IRT.
    page.parent.xref_set_key(root.xref, "NM", "null")
    for message, author, parent in (
        ("Check the units", "Moderator", root.xref),
        ("Agreed", "Second marker", root.xref),
    ):
        reply = page.add_text_annot((50, 140), f"{topic}: {message}")
        reply.set_info(title=author, creationDate="D:20261005101500Z")
        reply.set_irt_xref(parent)
        page.parent.xref_set_key(reply.xref, "RT", "/R")
        if message == "Check the units":
            followup = page.add_text_annot((50, 140), f"{topic}: Units confirmed")
            followup.set_info(title="First marker", modDate="D:20261005112000Z")
            followup.set_irt_xref(reply.xref)
            page.parent.xref_set_key(followup.xref, "RT", "/R")
            page.parent.xref_set_key(followup.xref, "State", "(Accepted)")
            page.parent.xref_set_key(followup.xref, "StateModel", "(Review)")


def comments_on(page):
    """Compare relationships by the actual parent comment, independent of PDF renumbering."""
    comments = list(page.annots() or ())
    contents = {a.xref: a.info["content"] for a in comments}
    result = {}
    for annot in comments:
        info = annot.info
        assert info["content"] not in result
        if annot.has_popup:
            assert page.parent.xref_get_key(annot.popup_xref, "Parent") == ("xref", f"{annot.xref} 0 R")
        assert page.parent.xref_get_key(annot.xref, "P") in [
            ("null", "null"), ("xref", f"{page.xref} 0 R"),
        ]
        result[info["content"]] = (
            annot.type[1], annot.has_popup, info["title"], info["subject"], info["creationDate"], info["modDate"],
            contents[annot.irt_xref] if annot.irt_xref else None,
            *(page.parent.xref_get_key(annot.xref, key) for key in ("RT", "State", "StateModel")),
        )
    return result


@pytest.mark.parametrize("scored", [True, False], ids=["scored", "annotation-only"])
def test_preserve_student_comment_threads_through_meld_and_return(tmp_path, scored):
    inputs = tmp_path / "submissions"
    originals = {}
    marked_pages = {}
    marksheets = {}
    for folder in ("Curie Marie_456_assignsubmission", "Einstein Albert_123_assignsubmission"):
        student_dir = inputs / folder
        student_dir.mkdir(parents=True)
        with pymupdf.open() as doc:
            page = doc.new_page(width=400, height=620)
            page.insert_text((45, 145), "Sample answer")
            add_thread(page, f"{folder} source")
            originals[folder] = comments_on(page)
            # The order in /Annots need not put a parent before its replies.
            refs = " ".join(f"{xref} 0 R" for xref, _, _ in reversed(page.annot_xrefs()))
            doc.xref_set_key(page.xref, "Annots", f"[{refs}]")
            doc.save(student_dir / "answer.pdf")

    packet_pdf = tmp_path / "assignment.pdf"
    marked_pdf = tmp_path / "marked.pdf"
    meld(inputs, [("Q1", 10)] if scored else [], packet_pdf)
    packet = inspect_packet(packet_pdf)
    with pymupdf.open(packet_pdf) as doc:
        for student in packet.students:
            folder = student.folder
            page = doc[student.files["answer.pdf"][0]]
            assert comments_on(page) == originals[folder]
            add_thread(page, f"{folder} marking")
            marked_pages[folder] = comments_on(page)
            if scored:
                sheet = doc[student.grade_page]
                add_thread(sheet, f"{folder} marksheet")
                marksheets[folder] = comments_on(sheet)
                for field in sheet.widgets():
                    if field.field_name.endswith("_q1"):
                        field.field_value = "7"
                        field.update()
        doc.save(marked_pdf)

    marked = inspect_packet(marked_pdf)
    returned = tmp_path / "returned"
    grades = {student.sid: student.scores for student in marked.students} if scored else {}
    export_packet(marked_pdf, marked, grades, returned)
    with ZipFile(returned / "Feedback.zip") as archive:
        for folder in originals:
            with pymupdf.open(stream=archive.read(f"{folder}/answer.pdf"), filetype="pdf") as pdf:
                assert len(pdf) == (2 if scored else 1)
                assert comments_on(pdf[0]) == marked_pages[folder]
                if scored:
                    assert comments_on(pdf[1]) == marksheets[folder]
                    assert "7 / 10" in pdf[1].get_text()
                # A link copied back to the packet's page tree could embed another
                # student's annotations even if the viewer never displays them.
                other = next(name for name in originals if name != folder)
                for xref in range(1, pdf.xref_length()):
                    kind, value = pdf.xref_get_key(xref, "Contents")
                    assert kind != "string" or other not in value
