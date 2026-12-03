"""Build the standalone Windows app and its extract-once download."""
from pathlib import Path
import shutil
import sys
import tempfile

sys.path.insert(0, SPECPATH)
from licence_notices import licence_data

root = Path(SPECPATH).parent
# tkinterdnd2's PyInstaller hook selects the native library for this build.
analysis = Analysis([str(root / "moodlemeld/__main__.py")], pathex=[str(root)],
                    excludes=["PIL.AvifImagePlugin", "PIL._avif"])
analysis.datas.extend(licence_data(analysis, root, workpath))
archive = PYZ(analysis.pure)
executable = EXE(archive, analysis.scripts, [], exclude_binaries=True,
                 name="MoodleMeld", console=False, upx=False,
                 icon=str(root / "moodlemeld/assets/MoodleMeld.ico"),
                 version=str(root / "packaging/windows-version.txt"))
bundle = COLLECT(executable, analysis.binaries, analysis.datas, name="MoodleMeld", upx=False)
with tempfile.TemporaryDirectory(dir=DISTPATH) as temporary:
    download = shutil.make_archive(str(Path(temporary) / "MoodleMeld-Windows"), "zip", bundle.name)
    Path(download).replace(Path(DISTPATH) / "MoodleMeld-Windows.zip")
