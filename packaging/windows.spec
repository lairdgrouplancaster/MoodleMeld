"""Build the standalone Windows executable, including drag-and-drop support."""
from pathlib import Path

from PyInstaller.utils.hooks import collect_all

root = Path(SPECPATH).parent
datas, binaries, hiddenimports = collect_all("tkinterdnd2")
analysis = Analysis([str(root / "moodlemeld/__main__.py")], pathex=[str(root)],
                    datas=datas, binaries=binaries, hiddenimports=hiddenimports)
archive = PYZ(analysis.pure)
executable = EXE(archive, analysis.scripts, analysis.binaries, analysis.datas, [],
                 name="MoodleMeld", console=False, upx=False,
                 icon=str(root / "assets/MoodleMeld.ico"),
                 version=str(root / "packaging/windows-version.txt"))
