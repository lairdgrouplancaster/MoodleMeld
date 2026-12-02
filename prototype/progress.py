"""Optional progress updates shared by the marking workflow and the desktop app."""

from collections.abc import Callable


ProgressCallback = Callable[[str, int | None, int | None], None]


def report(progress: ProgressCallback | None, message: str, current: int | None = None,
           total: int | None = None) -> None:
    """Report a one-based current item, or leave the counts unset for a single operation."""
    if progress is not None:
        progress(message, current, total)
