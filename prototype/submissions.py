"""Inventory Moodle student folders before extracting or writing any PDFs."""

from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
import shutil
from zipfile import BadZipFile, ZipFile

from .student_identity import student_details
from .unpack import safe_component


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

    @property
    def included_count(self):
        return len(self.groups)

    @property
    def total_count(self):
        return self.included_count + len(self.skipped_folders)

    @property
    def details(self):
        skipped = tuple(f"{folder} — no PDFs. This folder will be skipped." for folder in self.skipped_folders)
        omitted = tuple(f"{name} — non-PDF file omitted." for name in self.omitted_files)
        return skipped + omitted + identity_warnings(self.unknown_folders)

    def materialize(self, scratch):
        """Open exactly the PDFs selected in the inventory, preserving their display names."""
        if self.source.is_dir():
            return [(folder, [self.source / name for name in names]) for folder, names in self.groups]
        submissions = []
        with ZipFile(self.source) as archive:
            for folder, names in self.groups:
                paths = []
                for name in names:
                    target = scratch / folder / PurePosixPath(name).name
                    target.parent.mkdir(parents=True, exist_ok=True)
                    with archive.open(name) as original, target.open("xb") as copy:
                        shutil.copyfileobj(original, copy)
                    paths.append(target)
                submissions.append((folder, paths))
        return submissions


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
                yield relative.as_posix(), directory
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
                            yield "/".join(path.parts[:hidden]), True
                        continue
                    if (not member.is_dir() and path.suffix.lower() == ".pdf"
                            and not all(safe_component(part) for part in path.parts)):
                        raise ValueError(f"Unsupported path inside the ZIP: {member.filename}")
                    yield member.filename, member.is_dir()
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


def scan_submissions(source, *, previous_output=None):
    """Read names only, including empty directories recorded explicitly in a ZIP."""
    source = Path(source)
    folders = set()
    files = {}
    pdfs = defaultdict(list)
    for name, directory in _entries(source):
        path = PurePosixPath(name)
        folders.update(parent for parent in path.parents if parent.parts)
        if directory:
            if path.parts:
                folders.add(path)
        else:
            if path in files and path.suffix.lower() == ".pdf":
                raise ValueError(f"Duplicate PDF in the ZIP: {name}")
            files[path] = name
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
    skipped = []
    unknown = []
    for folder in students:
        if folder not in pdfs:
            skipped.append(folder.name)
            continue
        paths = sorted(pdfs[folder], key=lambda p: p.name.casefold())
        groups.append((folder.name, tuple(files[path] for path in paths)))
        if _unknown(folder.name):
            unknown.append(folder.name)
    omitted = sorted((str(path.relative_to(base)) for path in files if path.suffix.lower() != ".pdf"
                      and path.is_relative_to(base) and path.parent != base), key=str.casefold)
    return SubmissionPlan(source, tuple(groups), tuple(skipped), tuple(omitted), tuple(unknown))
