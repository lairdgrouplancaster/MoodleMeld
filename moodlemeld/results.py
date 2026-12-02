"""Keep completed desktop results in the user's local application data."""

from datetime import datetime, timezone
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory


def results_root():
    if sys.platform == "win32":
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        base = Path(os.environ.get("XDG_DATA_HOME", ""))
        if not base.is_absolute():
            base = Path.home() / ".local" / "share"
    return base / "MoodleMeld" / "Results"


def save_result(directory, name, write):
    """Publish a separate, permanent result only after its writer succeeds."""
    directory.mkdir(mode=0o700, parents=True, exist_ok=True)
    with TemporaryDirectory(prefix=".saving-", dir=directory) as working:
        stage = Path(working)
        write(stage / name)
        stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S-%f")
        completed = directory / f"{stamp}-{stage.name.removeprefix('.saving-')}"
        stage.rename(completed)
    return completed / name
