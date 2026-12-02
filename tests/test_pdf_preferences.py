import pytest

from moodlemeld import preferences
from moodlemeld.preferences import WarningThresholds, load_thresholds, save_thresholds


@pytest.fixture
def path(monkeypatch, tmp_path):
    settings = tmp_path / "MoodleMeld" / "preferences.json"
    monkeypatch.setattr(preferences, "_settings_path", lambda: settings)
    return settings


def test_defaults_and_saved_thresholds(path):
    assert load_thresholds() == WarningThresholds(10, 5)
    assert not path.exists()
    save_thresholds(WarningThresholds(0.25, 0))
    assert load_thresholds() == WarningThresholds(0.25, 0)
    save_thresholds(WarningThresholds(20, 8))
    assert load_thresholds() == WarningThresholds(20, 8)


@pytest.mark.parametrize("content", [
    b"broken", b"null", b"{}", b'{"size_mib": false, "first_page_annotations": 1}',
    b'{"size_mib": 0, "first_page_annotations": 5}', b'{"size_mib": 1, "first_page_annotations": 0.5}',
    b'{"size_mib": 5, "first_page_annotations": -1}', b'{"size_mib": 1e999, "first_page_annotations": 5}',
])
def test_invalid_settings_fall_back_to_defaults(path, content):
    path.parent.mkdir()
    path.write_bytes(content)
    assert load_thresholds() == WarningThresholds()


def test_save_failure_preserves_both_thresholds(path, monkeypatch):
    save_thresholds(WarningThresholds(12, 3))

    def fail_replace(*args):
        raise PermissionError("File is busy")

    monkeypatch.setattr(preferences.Path, "replace", fail_replace)
    with pytest.raises(PermissionError):
        save_thresholds(WarningThresholds(20, 9))
    assert load_thresholds() == WarningThresholds(12, 3)
    assert list(path.parent.iterdir()) == [path]


def test_edit_and_cancel_preferences(path, monkeypatch):
    tk = pytest.importorskip("tkinter")
    from tkinter import simpledialog
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    try:
        def save(dialog, window):
            assert (dialog.size.get(), dialog.annotations.get()) == ("10", "5")
            dialog.size.delete(0, "end")
            dialog.size.insert(0, "8.5")
            dialog.annotations.delete(0, "end")
            dialog.annotations.insert(0, "0")
            dialog.ok()

        monkeypatch.setattr(simpledialog.Dialog, "wait_window", save)
        saved = preferences.edit_thresholds(root, load_thresholds())
        assert load_thresholds() == saved == WarningThresholds(8.5, 0)

        def cancel(dialog, window):
            assert (dialog.size.get(), dialog.annotations.get()) == ("8.5", "0")
            dialog.size.delete(0, "end")
            dialog.cancel()

        monkeypatch.setattr(simpledialog.Dialog, "wait_window", cancel)
        assert preferences.edit_thresholds(root, load_thresholds()) is None
        assert load_thresholds() == saved
    finally:
        root.destroy()
