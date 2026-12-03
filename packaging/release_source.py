"""Assemble the source that accompanies one Windows or macOS download."""

import argparse
import ast
import bz2
import hashlib
from importlib import metadata
import json
import marshal
from pathlib import Path
import platform
import shutil
import subprocess
import sys
import tarfile
import tempfile
from urllib.request import Request, urlopen
import zipfile


ROOT = Path(__file__).resolve().parents[1]
CACHE = ROOT / "build/release-sources"
# This is the source distribution used by PyMuPDF's own setup.py, including
# MuPDF's thirdparty/ tree. An ordinary GitHub tag archive omits submodules.
MUPDF_HASHES = {
    "1.26.12": "6baf910928f404167ba49be6340195dec340795724722b331f5a2143f5aa0d01",
}


def sha256(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def read_url(url):
    return urlopen(Request(url, headers={"User-Agent": "MoodleMeld-release-source/1"}), timeout=90)


def supplied_manifest():
    """When rebuilding from a paired source ZIP, use the enclosed sources."""
    path = ROOT.parent / "build-manifest.json"
    if path.is_file() and (ROOT.parent / "upstream").is_dir():
        return json.loads(path.read_text(encoding="utf-8"))
    return {}


def cache_archive(filename, url, expected_hash=None):
    """Publish a cache entry only after the entire archive has downloaded."""
    if Path(filename).name != filename:
        raise ValueError(f"Invalid archive filename {filename}")
    for record in supplied_manifest().get("upstream_archives", []):
        if record["filename"] == filename and record["url"] == url:
            bundled = ROOT.parent / "upstream" / filename
            digest = sha256(bundled)
            if digest != record["sha256"] or (expected_hash and digest != expected_hash):
                raise ValueError(f"SHA-256 mismatch for supplied {filename}")
            return bundled
    CACHE.mkdir(parents=True, exist_ok=True)
    target = CACHE / filename
    receipt = CACHE / (filename + ".json")
    if target.is_file():
        if expected_hash and sha256(target) == expected_hash:
            return target
        if not expected_hash and receipt.is_file():
            cached = json.loads(receipt.read_text(encoding="utf-8"))
            if cached["url"] == url and sha256(target) == cached["sha256"]:
                return target
    print(f"Fetching {filename}", flush=True)
    with tempfile.NamedTemporaryFile(dir=CACHE, delete=False) as temporary:
        pending = Path(temporary.name)
    try:
        with read_url(url) as response, pending.open("wb") as output:
            shutil.copyfileobj(response, output)
        digest = sha256(pending)
        if expected_hash and digest != expected_hash:
            raise ValueError(f"SHA-256 mismatch for {filename}")
        if filename.endswith(".sh.bz2"):
            with bz2.open(pending) as script:
                if not script.read().startswith(b"#!"):
                    raise ValueError(f"Invalid compressed shell patch {filename}")
        elif not zipfile.is_zipfile(pending) and not tarfile.is_tarfile(pending):
            raise ValueError(f"Source download for {filename} is not an archive")
        pending.replace(target)
        receipt.write_text(json.dumps({"url": url, "sha256": digest}), encoding="utf-8")
    finally:
        pending.unlink(missing_ok=True)
    return target


def mupdf_source():
    import pymupdf

    version = pymupdf.mupdf_version
    name = f"mupdf-{version}-source.tar.gz"
    if version not in MUPDF_HASHES:
        raise ValueError(f"Record the publisher's source archive hash for MuPDF {version} before building.")
    return name, f"https://mupdf.com/downloads/archive/{name}", MUPDF_HASHES[version]


def prepare_mupdf():
    """Supply the same upstream archive to the notice and source collectors."""
    return cache_archive(*mupdf_source())


def bundled_distributions(sources):
    for dist in metadata.distributions():
        if any(dist.locate_file(file) in sources for file in dist.files or ()):
            yield dist


def build_distributions(analysis_path):
    from packaging.requirements import Requirement
    from packaging.utils import canonicalize_name

    analysis = ast.literal_eval(analysis_path.read_text(encoding="utf-8"))
    if sys.version not in analysis:
        raise ValueError("Run the source packager with the Python interpreter used to freeze the app.")
    sources = {
        Path(entry[1]) for section in analysis if isinstance(section, list)
        for entry in section if isinstance(entry, tuple) and len(entry) == 3
        and isinstance(entry[1], str) and entry[2] != "SYMLINK"
    }
    names = {dist.metadata["Name"] for dist in bundled_distributions(sources)}
    if "pymupdf" not in {canonicalize_name(name) for name in names}:
        raise ValueError(f"PyMuPDF is missing in {analysis_path}. Run in the environment used to build the app.")
    # Include the freezer, its hooks and their platform-specific build requirements.
    pending = sorted(names | {"PyInstaller"})
    versions = {}
    while pending:
        name = canonicalize_name(pending.pop())
        if name in versions:
            continue
        dist = metadata.distribution(name)
        versions[name] = dist.version
        for text in dist.requires or ():
            requirement = Requirement(text)
            if not requirement.marker or requirement.marker.evaluate():
                pending.append(requirement.name)
    return dict(sorted(versions.items()))


def pypi_sdist(name, version):
    supplied = supplied_manifest().get("pypi_sdists", {}).get(f"{name}=={version}")
    if supplied:
        return tuple(supplied)
    CACHE.mkdir(parents=True, exist_ok=True)
    reference = CACHE / f"pypi-{name}-{version}.json"
    if reference.is_file():
        return tuple(json.loads(reference.read_text(encoding="utf-8")))
    url = f"https://pypi.org/pypi/{name}/{version}/json"
    with read_url(url) as response:
        files = json.load(response)["urls"]
    sources = [item for item in files if item["packagetype"] == "sdist"]
    if len(sources) != 1:
        raise ValueError(f"Expected one source distribution for {name} {version}, found {len(sources)}")
    item = sources[0]
    source = item["filename"], item["url"], item["digests"]["sha256"]
    reference.write_text(json.dumps(source), encoding="utf-8")
    return source


def project_inputs():
    # Read the working versions of tracked project sources. Explicit new
    # release files also work when testing the packaging changes before commit.
    identifiers = ["moodlemeld/*.py", "tests/*.py", "packaging/*.py", "packaging/*.spec",
                   "packaging/*.sh", "packaging/*.txt", "packaging/notices/*.txt"]
    if (ROOT / ".git").exists():
        result = subprocess.check_output(["git", "ls-files", "-z", "--", *identifiers], cwd=ROOT)
        paths = {ROOT / item.decode("utf-8") for item in result.split(b"\0") if item}
    else:
        paths = {p for pattern in identifiers for p in ROOT.glob(pattern)}
    explicit = (
        "LICENSE", "README.md", "packaging/requirements.txt", ".github/workflows/macos-build.yml",
        "docs/verify-and-build.md", "docs/licence.md", "docs/images/moodlemeld-windows.png",
        "docs/images/marking-example.jpg", "docs/regenerate_screenshots.py", "docs/samples/Sample data.zip",
        "moodlemeld/assets/Icons.ai", "moodlemeld/assets/MoodleMeld.ico", "moodlemeld/assets/MoodleMeld.icns",
        "moodlemeld/licence_dialog.py", "packaging/release_source.py", "packaging/licence_notices.py",
        "packaging/python_source_deps.py", "packaging/wheel_sources.py", "packaging/release-requirements.txt",
    )
    paths.update(ROOT / item for item in explicit)
    return sorted(path for path in paths if path.is_file())


def verify_frozen_code(executable, build):
    from PyInstaller.archive.readers import CArchiveReader

    frozen = CArchiveReader(str(executable))
    if hashlib.sha256(frozen.raw_pkg_data()).hexdigest() != sha256(build / "MoodleMeld.pkg"):
        raise ValueError("The download and the local PyInstaller build come from different runs.")
    pyz = frozen.open_embedded_archive("PYZ.pyz")
    modules = {name: pyz.extract(name) for name in pyz.toc
               if name == "moodlemeld" or name.startswith("moodlemeld.")}
    modules["moodlemeld.__main__"] = marshal.loads(frozen.extract("__main__"))
    for name, code in modules.items():
        path = ROOT.joinpath(*name.split("."))
        source = path / "__init__.py" if path.is_dir() else path.with_suffix(".py")
        if compile(source.read_bytes(), code.co_filename, "exec", dont_inherit=True) != code:
            raise ValueError(f"{source.relative_to(ROOT)} changed since this binary was built.")


def verify_windows_download(zipped, build):
    folder = ROOT / "dist/MoodleMeld"
    files = {p.relative_to(folder).as_posix(): p for p in folder.rglob("*") if p.is_file()}
    members = [entry for entry in zipped.infolist() if not entry.is_dir()]
    if (len(members) != len(files) or {entry.filename for entry in members} != files.keys()
            or "MoodleMeld.exe" not in files):
        raise ValueError("The Windows ZIP must contain exactly the files from dist/MoodleMeld.")
    for entry in members:
        with zipped.open(entry) as stream:
            if hashlib.file_digest(stream, "sha256").hexdigest() != sha256(files[entry.filename]):
                raise ValueError(f"{entry.filename} differs from the local Windows build.")
    verify_frozen_code(files["MoodleMeld.exe"], build)


def archive_source(binary, destination):
    from python_source_deps import python_native_sources
    from wheel_sources import native_wheel_sources

    if sys.platform not in {"win32", "darwin"}:
        raise ValueError("Run the source packager on the Windows or macOS machine used to build the app.")
    target = "windows" if sys.platform == "win32" else "macos"
    build = ROOT / "build" / target
    with zipfile.ZipFile(binary) as zipped:
        if sys.platform == "win32":
            verify_windows_download(zipped, build)
        else:
            with tempfile.TemporaryDirectory() as temporary:
                executable = Path(temporary) / "MoodleMeld"
                with zipped.open("MoodleMeld.app/Contents/MacOS/MoodleMeld") as app, executable.open("wb") as out:
                    shutil.copyfileobj(app, out)
                verify_frozen_code(executable, build)
    versions = build_distributions(build / "Analysis-00.toc")
    python_version = platform.python_version()
    python_name = f"Python-{python_version}.tar.xz"
    python_url = f"https://www.python.org/ftp/python/{python_version}/{python_name}"
    python_source = cache_archive(python_name, python_url)
    sdists = {f"{name}=={version}": pypi_sdist(name, version) for name, version in versions.items()}
    upstream = list(sdists.values())
    upstream += [mupdf_source(), (python_name, python_url)]
    upstream.extend(python_native_sources(python_source))
    upstream.extend(native_wheel_sources())

    archives = {}
    for item in upstream:
        filename, url = item[:2]
        if filename in archives and archives[filename][0] != url:
            raise ValueError(f"Conflicting source locations for {filename}")
        archives[filename] = (url, cache_archive(*item))
    print(f"Assembling source for {binary.name}", flush=True)
    manifest = {
        "binary": binary.name, "binary_sha256": sha256(binary),
        "platform": sys.platform, "architecture": platform.machine(),
        "python": python_version, "python_distributions": versions,
        "pypi_sdists": sdists,
        "upstream_archives": [
            {"filename": name, "url": url, "sha256": sha256(path)}
            for name, (url, path) in sorted(archives.items())
        ],
    }
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=destination.parent, delete=False) as temporary:
        pending = Path(temporary.name)
    try:
        with zipfile.ZipFile(pending, "w") as out:
            for path in project_inputs():
                out.write(path, "MoodleMeld/" + path.relative_to(ROOT).as_posix(), zipfile.ZIP_DEFLATED)
            for filename, (_, path) in sorted(archives.items()):
                out.write(path, "upstream/" + filename)
            lock = "".join(f"{name}=={version}\n" for name, version in versions.items())
            out.writestr("build-requirements.txt", lock)
            out.writestr("build-manifest.json", json.dumps(manifest, indent=2) + "\n")
            out.writestr("REBUILD.txt", (
                f"This source accompanies {binary.name} (SHA-256 {manifest['binary_sha256']}).\n\n"
                f"Use CPython {python_version} with Tk on {platform.system()} ({platform.machine()}).\n"
                "Extract the ZIP and create a virtual environment. From its top-level folder, run\n"
                "  python -m pip install -r build-requirements.txt\n"
                "  cd MoodleMeld\n"
                f"  python -m PyInstaller --noconfirm packaging/{target}.spec\n\n"
                "The upstream/ folder contains source archives for the listed components, including\n"
                "MuPDF with its third-party sources. Keep upstream/ and build-manifest.json beside\n"
                "the MoodleMeld folder. The app build uses these verified archives for its notices.\n"
                "To build PyMuPDF itself locally, copy mupdf-*-source.tar.gz into the extracted\n"
                "PyMuPDF source directory as mupdf.tgz and follow setup.py. Each upstream archive has its\n"
                "own licence and build instructions. For marking, see MoodleMeld/README.md.\n"
                "For tests and build commands, see MoodleMeld/docs/verify-and-build.md.\n"
            ))
        pending.replace(destination)
    finally:
        pending.unlink(missing_ok=True)
    print(f"Wrote {destination.name}", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--prepare-mupdf", action="store_true", help="cache native source before building")
    parser.add_argument("--binary", type=Path, help="finished Windows or macOS app ZIP")
    parser.add_argument("--output", type=Path, help="source ZIP to create for this download")
    args = parser.parse_args()
    if args.prepare_mupdf and not args.binary and not args.output:
        print(prepare_mupdf())
    elif args.binary and args.output and not args.prepare_mupdf:
        if not args.binary.is_file() or args.binary.resolve() == args.output.resolve():
            parser.error("Supply an existing binary and a distinct source ZIP path.")
        archive_source(args.binary, args.output)
    else:
        parser.error("Choose --prepare-mupdf or supply both --binary and --output.")


if __name__ == "__main__":
    main()
