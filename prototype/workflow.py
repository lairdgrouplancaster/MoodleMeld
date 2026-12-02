"""Desktop workflow for creating a packet and returning its reviewed marks."""

from __future__ import annotations

import os
import shutil
import stat
from collections import defaultdict
from contextlib import suppress
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZIP_DEFLATED, ZipFile

import xlsxwriter

from prototype.marks import format_mark, sum_marks
from prototype.packet import create_packet
from prototype.student_identity import student_details as _student_details
from prototype.unpack import Packet, export_pdfs, inspect_packet, safe_component


def _discover(source: Path, scratch: Path, previous_output: Path | None = None) -> list[tuple[str, list[Path]]]:
    """Read either student folders directly or the same tree under a ZIP wrapper."""
    groups: dict[tuple[str, ...], list[Path]] = defaultdict(list)

    if source.is_dir():
        for file in source.rglob("*"):
            parts = file.relative_to(source).parts
            if file.is_file() and file.suffix.lower() == ".pdf" and not _ignored(parts):
                groups[parts[:-1]].append(file)
        if previous_output is not None and len(groups) > 1:
            # The selected packet can sit beside the student folders, including
            # when a common wrapper directory encloses the whole assignment.
            parent = min(groups, key=len)
            files = groups[parent]
            if (len(files) == 1 and all(k == parent or k[:-1] == parent for k in groups)
                    and files[0].parent.samefile(previous_output.parent) and files[0].samefile(previous_output)):
                del groups[parent]
    elif source.suffix.lower() == ".zip":
        try:
            with ZipFile(source) as archive:
                for member in archive.infolist():
                    name = PurePosixPath(member.filename)
                    if member.is_dir() or name.suffix.lower() != ".pdf" or _ignored(name.parts):
                        continue
                    if not all(safe_component(part) for part in name.parts):
                        raise ValueError(f"Unsupported path inside the ZIP: {member.filename}")
                    target = scratch.joinpath(*name.parts)
                    target.parent.mkdir(exist_ok=True, parents=True)
                    if target.exists():
                        raise ValueError(f"Duplicate PDF in the ZIP: {member.filename}")
                    with archive.open(member) as original, target.open("xb") as copy:
                        shutil.copyfileobj(original, copy)
                    groups[name.parts[:-1]].append(target)
        except BadZipFile as exc:
            raise ValueError("This file could not be read as a ZIP archive.") from exc
    else:
        raise ValueError("Choose a Moodle submission folder or ZIP.")

    if not groups:
        raise ValueError("No PDF submissions were found.")
    if () in groups or len({parts[:-1] for parts in groups}) != 1:
        raise ValueError("Expected one folder per student, each containing their submitted PDFs.")
    folders = sorted(groups, key=lambda parts: parts[-1].casefold())
    return [(parts[-1], sorted(groups[parts], key=lambda p: p.name.casefold())) for parts in folders]


def _ignored(parts: tuple[str, ...]) -> bool:
    return any((part.startswith(".") and part != "..") or part == "__MACOSX" for part in parts)


def _check_replacement(destination: Path, confirmed: os.stat_result) -> None:
    try:
        current = destination.stat()
    except FileNotFoundError:
        current = None
    if (current is None or not os.path.samestat(confirmed, current)
            or (confirmed.st_size, confirmed.st_mtime_ns) != (current.st_size, current.st_mtime_ns)):
        raise FileExistsError(f"{destination.name} changed after confirmation. Choose the output file again.")
    if not stat.S_ISREG(current.st_mode):
        raise ValueError("Choose a regular PDF file to replace.")


def meld(source: Path, questions: list[tuple[str, float]], destination: Path, *,
         show_student_names: bool = False, show_student_numbers: bool = False,
         replace_existing: os.stat_result | None = None) -> None:
    target = destination
    if replace_existing is not None:
        _check_replacement(destination, replace_existing)
        if source.samefile(destination):
            raise ValueError("Choose an output separate from the Moodle input.")
        # Keep any existing symlink pointing to the published file.
        target = destination.resolve(strict=True)
    elif destination.exists():
        raise FileExistsError(f"Choose a new filename. {destination.name} already exists.")
    with TemporaryDirectory(dir=target.parent) as work:
        scratch = Path(work)
        submissions = _discover(source, scratch / "inputs", destination if replace_existing is not None else None)
        if replace_existing is not None and source.is_dir():
            if any(os.path.samestat(path.stat(), replace_existing) for _, paths in submissions for path in paths):
                raise ValueError("Choose an output separate from the original student PDFs.")
        staged = scratch / "packet.pdf"
        create_packet(submissions, questions, staged, show_student_names=show_student_names,
                      show_student_numbers=show_student_numbers)
        if replace_existing is not None:
            _check_replacement(destination, replace_existing)
            if target != destination:
                _check_replacement(target, replace_existing)
            try:
                staged.replace(target)
            except PermissionError as exc:
                raise PermissionError(f"Could not replace {destination.name}. Close it if it is open "
                                      "or choose another filename.") from exc
            return
        # The exclusive open also protects a destination created during the build.
        with staged.open("rb") as completed, destination.open("xb") as output:
            try:
                shutil.copyfileobj(completed, output)
            except OSError:
                output.close()
                destination.unlink(missing_ok=True)
                raise


def _write_workbook(packet: Packet, scores: dict[int, list[float]], path: Path) -> None:
    with xlsxwriter.Workbook(path) as book:
        sheet = book.add_worksheet("Marks")
        header = book.add_format({"bold": True, "font_color": "white", "bg_color": "#204759",
                                  "text_wrap": True, "valign": "vcenter"})
        total_style = book.add_format({"bold": True})
        identities = [_student_details(student.folder) for student in packet.students]
        identity_headers = ("First name", "Last name", "ID number")
        for col, title in enumerate(identity_headers):
            sheet.write_string(0, col, title, header)
            width = max(len(title), *(len(identity[col]) for identity in identities))
            sheet.set_column(col, col, min(50, max(14, width + 2)))
        first_mark = len(identity_headers)
        for col, (label, limit) in enumerate(packet.questions, start=first_mark):
            sheet.write_string(0, col, f"{label} (/{format_mark(limit)})", header)
            sheet.set_column(col, col, min(45, max(14, len(label) + 7)))
        total_col = first_mark + len(packet.questions)
        possible = sum_marks(limit for _, limit in packet.questions)
        sheet.write_string(0, total_col, f"Total (/{format_mark(possible)})", header)
        sheet.set_column(total_col, total_col, 16)
        folder_col = total_col + 1
        sheet.write_string(0, folder_col, "Moodle submission", header)
        sheet.set_column(folder_col, folder_col, min(75, max(30, max(len(s.folder) for s in packet.students) + 2)))
        sheet.set_row(0, 32)
        for row, (student, identity) in enumerate(zip(packet.students, identities), start=1):
            for col, value in enumerate(identity):
                if value:
                    sheet.write_string(row, col, value)
            sheet.write_string(row, folder_col, student.folder)
            marks = scores[student.sid]
            for col, mark in enumerate(marks, start=first_mark):
                sheet.write_number(row, col, mark)
            mark_range = xlsxwriter.utility.xl_range(row, first_mark, row, total_col - 1)
            sheet.write_formula(row, total_col, f"=SUM({mark_range})", total_style, float(sum_marks(marks)))
        sheet.freeze_panes(1, first_mark)
        sheet.autofilter(0, 0, len(packet.students), folder_col)


def _publish_feedback(stage: Path, destination: Path) -> None:
    """Copy completed outputs into a new folder, including on synced drives."""
    destination.mkdir()
    created_dirs = [destination]
    created_files = []

    def copy_new(source: Path, target: Path) -> None:
        if source.is_dir():
            target.mkdir()
            created_dirs.append(target)
            for child in source.iterdir():
                copy_new(child, target / child.name)
        else:
            with source.open("rb") as saved, target.open("xb") as output:
                created_files.append(target)
                shutil.copyfileobj(saved, output)

    try:
        # Put the Moodle upload last. A sync client can hold an entire
        # populated directory open even while it allows individual file writes.
        copy_new(stage / "Feedback", destination / "Feedback")
        for name in ("Marks.xlsx", "Feedback.zip"):
            if (stage / name).is_file():
                copy_new(stage / name, destination / name)
    except BaseException:
        # Another process may have added files to the new folder meanwhile.
        # Remove only our own files, and directories that are still empty.
        for file in reversed(created_files):
            with suppress(OSError):
                file.unlink()
        for folder in reversed(created_dirs):
            with suppress(OSError):
                folder.rmdir()
        raise


def _validate_scores(packet: Packet, scores: dict[int, list[float]]) -> None:
    if scores.keys() != {student.sid for student in packet.students}:
        raise ValueError("Review the marks for every submission.")
    for student in packet.students:
        marks = scores[student.sid]
        if len(marks) != len(packet.questions):
            raise ValueError(f"Review every question for {student.folder}.")
        for value, (question, limit) in zip(marks, packet.questions):
            if isinstance(value, bool) or not isinstance(value, (float, int)) or not 0 <= value <= limit:
                raise ValueError(f"{student.folder}, {question}: enter a number between 0 and {limit:g}.")


def export_packet(
    pdf: Path, packet: Packet, scores: dict[int, list[float]], destination: Path,
    *, marker_initials: str = "", zip_feedback: bool = True,
) -> None:
    if pdf.resolve() != packet.pdf.resolve():
        raise ValueError("Choose the same PDF that you reviewed.")
    if destination.exists():
        raise FileExistsError(f"Choose a new output folder. {destination.name} already exists.")
    if packet.questions or scores:
        _validate_scores(packet, scores)

    with TemporaryDirectory(ignore_cleanup_errors=True) as work:
        stage = Path(work)
        feedback = stage / "Feedback"
        export_pdfs(packet, feedback, scores, marker_initials=marker_initials.strip())
        if zip_feedback:
            with ZipFile(stage / "Feedback.zip", "x", ZIP_DEFLATED) as archive:
                for file in feedback.glob("*/*"):
                    archive.write(file, file.relative_to(feedback))
        if packet.questions:
            _write_workbook(packet, scores, stage / "Marks.xlsx")
        _publish_feedback(stage, destination)
