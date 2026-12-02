"""Inventory Moodle submissions and check submitted PDFs before melding."""

from collections import defaultdict
from contextlib import ExitStack
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
import shutil
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZipFile

import pymupdf

from .preferences import DEFAULT_MAX_PDFS_PER_STUDENT, WarningThresholds
from .progress import ProgressCallback, report
from .student_identity import student_details
from .unpack import safe_component

MIB = 1024 ** 2


def _unknown(folder):
    return not any(student_details(folder))


def identity_warnings(folders):
    return tuple(f"{folder} — name and ID fields will be blank. Feedback still goes to this folder."
                 for folder in folders if _unknown(folder))


@dataclass(frozen=True)
class SubmissionPlan:
    source: Path
    groups: tuple[tuple[str, tuple[str, ...]], ...]
    skipped_folders: tuple[str, ...]
    omitted_files: tuple[str, ...]
    unknown_folders: tuple[str, ...]
    fingerprints: tuple[tuple[int, int], ...]

    @property
    def included_count(self):
        return len(self.groups)

    @property
    def total_count(self):
        return self.included_count + len(self.skipped_folders)

    @property
    def file_count(self):
        return sum(len(names) for _, names in self.groups)

    @property
    def details(self):
        skipped = tuple(f"{folder} — no PDFs. This folder will be skipped." for folder in self.skipped_folders)
        omitted = tuple(f"{name} — non-PDF file omitted." for name in self.omitted_files)
        return skipped + omitted + identity_warnings(self.unknown_folders)

    def materialize(self, scratch, *, progress: ProgressCallback | None = None):
        """Open exactly the PDFs selected in the inventory, preserving their display names."""
        if self.source.is_dir():
            return [(folder, [self.source / name for name in names]) for folder, names in self.groups]
        submissions = []
        current = 0
        total = self.file_count
        with ZipFile(self.source) as archive:
            for folder, names in self.groups:
                paths = []
                for name in names:
                    target = scratch / folder / PurePosixPath(name).name
                    current += 1
                    report(progress, f"Extracting {folder}/{target.name}", current, total)
                    _extract_pdf(archive, name, target, folder)
                    paths.append(target)
                submissions.append((folder, paths))
        return submissions


def _extract_pdf(archive, name, target, folder):
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        with archive.open(name) as original, target.open("xb") as copy:
            shutil.copyfileobj(original, copy)
    except Exception as exc:
        raise ValueError(f"Could not extract {folder}/{PurePosixPath(name).name} from the ZIP. {exc}") from exc


def _pdf_warning(path, display_name, thresholds):
    try:
        size = path.stat().st_size
        with pymupdf.open(path) as pdf:
            if not pdf.is_pdf or pdf.needs_pass or not pdf.page_count:
                raise ValueError("Choose a readable, unlocked PDF with at least one page.")
            # Read the array itself, including links, widgets and popup annotations.
            first_page = pymupdf._as_pdf_document(pdf).pdf_lookup_page_obj(0)
            count = first_page.pdf_dict_gets("Annots").pdf_array_len()
    except pymupdf.FileDataError as exc:
        raise ValueError(f"Could not inspect {display_name}. The PDF is empty or unreadable.") from exc
    except Exception as exc:
        raise ValueError(f"Could not inspect {display_name}. {exc}") from exc

    reasons = []
    size_mib = size / MIB
    if size_mib > thresholds.size_mib:
        measured = f"{size_mib:,.2f} MiB"
        if round(size_mib, 2) <= thresholds.size_mib:
            measured = f"{size_mib:,.6f} MiB ({size:,} bytes)"
        reasons.append(f"File size {measured} exceeds {thresholds.size_mib:g} MiB.")
    if count > thresholds.first_page_annotations:
        noun = "annotation" if count == 1 else "annotations"
        reasons.append(f"Page 1 has {count} {noun} (warning above {thresholds.first_page_annotations}).")
    if reasons:
        return f"{display_name} — {' '.join(reasons)}"
    return None


def inspect_submission_pdfs(plan: SubmissionPlan, thresholds: WarningThresholds, *,
                            progress: ProgressCallback | None = None) -> tuple[str, ...]:
    """Report advisory size and first-page annotation warnings for the selected PDFs."""
    warnings = []
    total = plan.file_count
    with ExitStack() as stack:
        archive = None
        if not plan.source.is_dir():
            archive = stack.enter_context(ZipFile(plan.source))
            scratch_pdf = Path(stack.enter_context(TemporaryDirectory())) / "submission.pdf"
        current = 0
        for folder, names in plan.groups:
            for name in names:
                current += 1
                display_name = f"{folder}/{PurePosixPath(name).name}"
                report(progress, f"Checking {display_name}", current, total)
                if archive is None:
                    path = plan.source / name
                else:
                    path = scratch_pdf
                    _extract_pdf(archive, name, path, folder)
                warning = _pdf_warning(path, display_name, thresholds)
                if warning:
                    warnings.append(warning)
                if archive is not None:
                    path.unlink()
    return tuple(warnings)


def _metadata(part):
    return ((part.startswith(".") and part != "..")
            or part.casefold() in {"__macosx", "thumbs.db", "desktop.ini"})


def _entries(source):
    if source.is_dir():
        for path in source.rglob("*"):
            relative = path.relative_to(source)
            if any(_metadata(part) for part in relative.parts):
                continue
            directory = path.is_dir()
            if directory or path.is_file():
                fingerprint = None
                if not directory and path.suffix.lower() == ".pdf":
                    stat = path.stat()
                    fingerprint = (stat.st_size, stat.st_mtime_ns)
                yield relative.as_posix(), directory, fingerprint
    elif source.suffix.lower() == ".zip":
        try:
            with ZipFile(source) as archive:
                for member in archive.infolist():
                    path = PurePosixPath(member.filename)
                    if path.is_absolute() or ".." in path.parts:
                        raise ValueError(f"Unsupported path inside the ZIP: {member.filename}")
                    hidden = next((i for i, part in enumerate(path.parts) if _metadata(part)), None)
                    if hidden is not None:
                        # Some ZIP writers omit explicit directory entries. A
                        # student folder containing only .DS_Store still exists.
                        if hidden:
                            yield "/".join(path.parts[:hidden]), True, None
                        continue
                    if (not member.is_dir() and path.suffix.lower() == ".pdf"
                            and not all(safe_component(part) for part in path.parts)):
                        raise ValueError(f"Unsupported path inside the ZIP: {member.filename}")
                    yield member.filename, member.is_dir(), (member.file_size, member.CRC)
        except BadZipFile as exc:
            raise ValueError("This file could not be read as a ZIP archive.") from exc
    else:
        raise ValueError("Choose a Moodle submission folder or ZIP.")


def _roster_root(pdf_folders, folders):
    if pdf_folders:
        parents = {path.parent for path in pdf_folders}
        if PurePosixPath(".") in pdf_folders or len(parents) != 1:
            raise ValueError("Expected one folder per student, each containing their submitted PDFs.")
        base = parents.pop()
        for ancestor in (base, *base.parents):
            if not ancestor.parts:
                continue
            if any(p.parent == ancestor.parent and p != ancestor for p in folders):
                raise ValueError("Expected the submitted PDFs directly inside each student folder. "
                                 "Select the folder containing the student folders, or check the "
                                 f"folder structure around {ancestor}.")
            if ("_assignsubmission" in ancestor.name.casefold()
                    and all(_unknown(p.name) for p in pdf_folders)):
                raise ValueError(f"Expected the submitted PDFs directly inside {ancestor}.")
        return base
    # An all-empty or non-PDF batch can still have a wrapper. Stop at the
    # siblings, or at a single identifiable Moodle submission folder.
    base = PurePosixPath(".")
    while True:
        children = [path for path in folders if path.parent == base]
        if len(children) != 1 or not _unknown(children[0].name):
            return base
        child = children[0]
        if not any(path.parent == child for path in folders):
            return base
        base = child


def check_pdf_count(folder, count, maximum):
    if type(maximum) is not int or maximum < 1:
        raise ValueError("Enter a positive whole number for the maximum PDFs per student folder.")
    if not 1 <= count <= maximum:
        allowed = "1 PDF" if maximum == 1 else f"1 to {maximum} PDFs"
        raise ValueError(f"{folder} contains {count} PDFs. Each student folder must contain {allowed}. "
                         "You can change the maximum in Preferences.")


def scan_submissions(source, *, previous_output=None, max_pdfs_per_student=DEFAULT_MAX_PDFS_PER_STUDENT):
    """Read names and PDF file metadata, including empty directories recorded in a ZIP."""
    source = Path(source)
    folders = set()
    files = {}
    pdfs = defaultdict(list)
    for name, directory, fingerprint in _entries(source):
        path = PurePosixPath(name)
        folders.update(parent for parent in path.parents if parent.parts)
        if directory:
            if path.parts:
                folders.add(path)
        else:
            if path in files and path.suffix.lower() == ".pdf":
                raise ValueError(f"Duplicate PDF in the ZIP: {name}")
            files[path] = (name, fingerprint)
            if path.suffix.lower() == ".pdf":
                pdfs[path.parent].append(path)

    if previous_output is not None and source.is_dir() and pdfs:
        # An earlier marking PDF saved alongside the student folders is an output.
        parent = min(pdfs, key=lambda p: len(p.parts))
        candidates = pdfs[parent]
        if len(candidates) == 1 and (not parent.parts or len(pdfs) > 1 and all(
                p == parent or p.parent == parent for p in pdfs)):
            prior = source / candidates[0]
            if prior.parent.samefile(previous_output.parent) and prior.samefile(previous_output):
                del pdfs[parent]
                del files[candidates[0]]
    base = _roster_root(pdfs, folders)
    students = sorted((path for path in folders if path.parent == base), key=lambda p: p.name.casefold())
    groups = []
    fingerprints = []
    skipped = []
    unknown = []
    for folder in students:
        if folder not in pdfs:
            skipped.append(folder.name)
            continue
        paths = sorted(pdfs[folder], key=lambda p: p.name.casefold())
        check_pdf_count(folder.name, len(paths), max_pdfs_per_student)
        groups.append((folder.name, tuple(files[path][0] for path in paths)))
        fingerprints.extend(files[path][1] for path in paths)
        if _unknown(folder.name):
            unknown.append(folder.name)
    omitted = sorted((str(path.relative_to(base)) for path in files if path.suffix.lower() != ".pdf"
                      and path.is_relative_to(base) and path.parent != base), key=str.casefold)
    return SubmissionPlan(source, tuple(groups), tuple(skipped), tuple(omitted), tuple(unknown), tuple(fingerprints))
