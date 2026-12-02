"""Collect the notices for the packages and runtimes in a PyInstaller build."""

import ast
from importlib.metadata import version
from pathlib import Path, PurePosixPath
import platform
import re
import sys
import sysconfig
import tarfile

import pymupdf

from release_source import bundled_distributions, cache_archive, prepare_mupdf, pypi_sdist
from wheel_sources import NANOBIND_SOURCE


def is_notice(name):
    name = name.lower()
    return name.startswith(("license", "licence", "copying", "notice", "copyright", "ofl.")) or name in {
        "ftl.txt", "leptonica-license.txt",
    }


def decode_notice(data):
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("latin-1")


def mupdf_notices():
    version = pymupdf.mupdf_version
    cmap_notices = set()
    # Stream the upstream archive once. Only read notice contents into memory.
    with tarfile.open(prepare_mupdf(), "r|gz") as archive:
        for member in archive:
            path = PurePosixPath(*PurePosixPath(member.name).parts[1:])
            if not member.isfile() or not path.parts:
                continue
            if path.parts[:2] == ("resources", "cmaps"):
                header = archive.extractfile(member).read(8192)
                notice = b"\n".join(line.removeprefix(b"%%Copyright:").strip()
                                    for line in header.splitlines() if line.startswith(b"%%Copyright:"))
                if notice and notice not in cmap_notices:
                    cmap_notices.add(notice)
                    yield f"MuPDF {version} / {path}", decode_notice(notice)
            if (path.as_posix() in {"COPYING", "thirdparty/libjpeg/README"}
                    or (path.parts[0] in {"thirdparty", "resources"} and is_notice(path.name))):
                yield f"MuPDF {version} / {path}", decode_notice(archive.extractfile(member).read())


def barcode_notices():
    # ZXing's wheel carries its Apache licence; its sdist preserves additional
    # author notices in headers and in C sources, including Zint and libzueci.
    zxing_version = version("zxing-cpp")
    sdist = cache_archive(*pypi_sdist("zxing-cpp", zxing_version))
    seen = set()
    comments = re.compile(r"/\*.*?\*/|//[^\n]*(?:\n[ \t]*//[^\n]*)*", re.DOTALL)
    with tarfile.open(sdist, "r|gz") as archive:
        for member in archive:
            path = PurePosixPath(*PurePosixPath(member.name).parts[1:])
            if (not member.isfile() or path.suffix not in {".c", ".cpp", ".h"}
                    or path.parts[:2] not in {("core", "src"), ("zint", "backend")}):
                continue
            source = decode_notice(archive.extractfile(member).read())
            notices = []
            for match in comments.finditer(source):
                comment = match.group()
                if "copyright" in comment.lower() and comment not in seen:
                    seen.add(comment)
                    notices.append(comment)
            if notices:
                yield f"zxing-cpp {zxing_version} / {path}", "\n".join(notices)
    with tarfile.open(cache_archive(*NANOBIND_SOURCE), "r|gz") as archive:
        for member in archive:
            path = PurePosixPath(member.name)
            if member.isfile() and is_notice(path.name):
                yield str(path), decode_notice(archive.extractfile(member).read())


def licence_data(analysis, root, workpath):
    """Return PyInstaller DATA entries, preserving upstream licence files verbatim."""
    entries = [("LICENSE", str(root / "LICENSE"), "DATA"),
               ("packaging/windows-version.txt", str(root / "packaging/windows-version.txt"), "DATA")]
    sections = {}
    collected = analysis.pure + analysis.binaries + analysis.datas + analysis.scripts
    sources = {Path(source) for _, source, kind in collected if kind != "SYMLINK"}
    # Select by installed file ownership so optional packages and native extensions
    # are covered without pulling in unrelated tools installed in the build venv.
    for dist in bundled_distributions(sources):
        files = dist.files or []
        name = dist.metadata["Name"]
        notices = [f for f in files if any(p.endswith(".dist-info") for p in f.parts)
                   and ("licenses" in f.parts or is_notice(f.name))]
        if not notices:
            raise ValueError(f"No installed licence file for bundled distribution {name} {dist.version}")
        for notice in notices:
            relative = PurePosixPath(*notice.parts[1:])
            source = Path(dist.locate_file(notice))
            entries.append((f"licences/{name}/{relative}", str(source), "DATA"))
            sections[f"{name} {dist.version} / {relative}"] = decode_notice(source.read_bytes())

    python_locations = [Path(sys.base_prefix), Path(sysconfig.get_path("stdlib"))]
    python_licence = next((p / "LICENSE.txt" for p in python_locations if (p / "LICENSE.txt").is_file()), None)
    if python_licence is None:
        raise FileNotFoundError(f"Missing the Python distribution's LICENSE.txt in {python_locations}")
    sections[f"Python {platform.python_version()} / LICENSE.txt"] = decode_notice(python_licence.read_bytes())
    for dest, source, _ in analysis.datas:
        path = Path(source)
        if Path(dest).name.lower() == "license.terms":
            sections[f"Tcl/Tk / {path.parent.name}/{path.name}"] = decode_notice(path.read_bytes())
        if path.name == "tkdnd.tcl":
            header = decode_notice(path.read_bytes()).split("package require Tk", 1)[0].strip()
            sections["TkDND / tkdnd.tcl"] = header

    # The wheel's COPYING is a one-line dual-licence notice. Its table module
    # also preserves the copyright and MIT terms for code ported from pdfplumber.
    table = Path(pymupdf.__file__).with_name("table.py")
    sections["PyMuPDF / table.py"] = ast.get_docstring(ast.parse(table.read_text(encoding="utf-8")))
    sections.update(mupdf_notices())
    sections.update(barcode_notices())
    output = Path(workpath) / "THIRD-PARTY-NOTICES.txt"
    with output.open("w", encoding="utf-8", newline="\n") as stream:
        stream.write("Third-party notices for this MoodleMeld build\n\n")
        stream.write("PyMuPDF and MuPDF are distributed with MoodleMeld under the GNU Affero "
                     "General Public License, version 3. This software is based in part on the work "
                     "of the Independent JPEG Group.\n")
        for title in sorted(sections, key=str.casefold):
            stream.write(f"\n\n{title}\n{'=' * len(title)}\n\n{sections[title].strip()}\n")
    entries.append((output.name, str(output), "DATA"))
    return entries
