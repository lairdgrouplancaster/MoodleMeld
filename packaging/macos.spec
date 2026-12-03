"""Build a standalone MoodleMeld.app for the architecture of this Mac."""
import os
import platform
import re
import sys
from pathlib import Path
from tkinter import TclVersion

import tkinterdnd2

sys.path.insert(0, SPECPATH)
from licence_notices import licence_data

root = Path(SPECPATH).parent
windows_version = (root / "packaging/windows-version.txt").read_text(encoding="utf-8")
version = re.search(r"StringStruct\('ProductVersion', '([\d.]+)'\)", windows_version).group(1)
tag = os.environ.get("GITHUB_REF", "")
if tag.startswith("refs/tags/") and tag != f"refs/tags/v{version}":
    raise ValueError(f"The release tag {tag} does not match the app version {version}.")

dnd_root = Path(tkinterdnd2.__file__).parent / "tkdnd"
dnd_folder = {"arm64": "osx-arm64", "x86_64": "osx-x64"}[platform.machine()]
if TclVersion >= 9 and (dnd_root / (dnd_folder + "-tcl9")).is_dir():
    dnd_folder += "-tcl9"
analysis = Analysis([str(root / "moodlemeld/__main__.py")], pathex=[str(root)],
                    datas=[(str(dnd_root / dnd_folder), "tkinterdnd2/tkdnd/" + dnd_folder)])
analysis.datas.extend(licence_data(analysis, root, workpath))
archive = PYZ(analysis.pure)
executable = EXE(archive, analysis.scripts, [], exclude_binaries=True,
                 name="MoodleMeld", console=False, upx=False)
files = COLLECT(executable, analysis.binaries, analysis.datas, name="MoodleMeld", upx=False)
app = BUNDLE(files, name="MoodleMeld.app", icon=str(root / "moodlemeld/assets/MoodleMeld.icns"),
             bundle_identifier="io.github.lairdgrouplancaster.MoodleMeld", version=version,
             info_plist={"CFBundleVersion": version, "NSHighResolutionCapable": True})
