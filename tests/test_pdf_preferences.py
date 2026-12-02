import pytest

from moodlemeld import preferences
from moodlemeld.preferences import WarningThresholds, load_thresholds, save_thresholds


@pytest.fixture
def path(monkeypatch, tmp_path):
    settings = tmp_path / "MoodleMeld" / "preferences.json"
    monkeypatch.setattr(preferences, "_settings_path", lambda: settings)
    return settings


def test_defaults_and_saved_thresholds(path):
    assert load_thresholds() == WarningThresholds(10, 5, 9)
    assert not path.exists()
    save_thresholds(WarningThresholds(0.25, 0))
    assert load_thresholds() == WarningThresholds(0.25, 0)
    save_thresholds(WarningThresholds(20, 8, 12))
    assert load_thresholds() == WarningThresholds(20, 8, 12)


def test_existing_preferences_keep_custom_warnings(path):
    path.parent.mkdir()
    path.write_text('{"size_mib": 6.5, "first_page_annotations": 2}', encoding="utf-8")
    assert load_thresholds() == WarningThresholds(6.5, 2, 9)


@pytest.mark.parametrize("content", [
    b"broken", b"null", b"{}", b'{"size_mib": false, "first_page_annotations": 1}',
    b'{"size_mib": 0, "first_page_annotations": 5}', b'{"size_mib": 1, "first_page_annotations": 0.5}',
    b'{"size_mib": 5, "first_page_annotations": -1}', b'{"size_mib": 1e999, "first_page_annotations": 5}',
    b'{"size_mib": 7, "first_page_annotations": 2, "max_pdfs_per_student": 0}',
    b'{"size_mib": 7, "first_page_annotations": 2, "max_pdfs_per_student": -2}',
    b'{"size_mib": 7, "first_page_annotations": 2, "max_pdfs_per_student": 1.5}',
    b'{"size_mib": 7, "first_page_annotations": 2, "max_pdfs_per_student": true}',
])
def test_invalid_settings_fall_back_to_defaults(path, content):
    path.parent.mkdir()
    path.write_bytes(content)
    assert load_thresholds() == WarningThresholds()


def test_save_failure_preserves_preferences(path, monkeypatch):
    save_thresholds(WarningThresholds(12, 3, 1))

    def fail_replace(*args):
        raise PermissionError("File is busy")

    monkeypatch.setattr(preferences.Path, "replace", fail_replace)
    with pytest.raises(PermissionError):
        save_thresholds(WarningThresholds(20, 9, 20))
    assert load_thresholds() == WarningThresholds(12, 3, 1)
    assert list(path.parent.iterdir()) == [path]


def test_edit_and_cancel_preferences(path, monkeypatch):
    tk = pytest.importorskip("tkinter")
    from tkinter import messagebox, simpledialog
    try:
        root = tk.Tk()
    except tk.TclError as exc:
        pytest.skip(f"Tk display unavailable: {exc}")
    root.withdraw()
    try:
        def save(dialog, window):
            assert (dialog.size.get(), dialog.annotations.get(), dialog.max_pdfs.get()) == ("10", "5", "9")
            dialog.max_pdfs.delete(0, "end")
            dialog.max_pdfs.insert(0, "2.5")
            errors = []
            monkeypatch.setattr(messagebox, "showerror", lambda title, message, **kw: errors.append(message))
            dialog.ok()
            assert errors and "maximum PDFs" in errors[0]
            assert not path.exists()
            dialog.max_pdfs.delete(0, "end")
            dialog.max_pdfs.insert(0, "14")
            dialog.size.delete(0, "end")
            dialog.size.insert(0, "8.5")
            dialog.annotations.delete(0, "end")
            dialog.annotations.insert(0, "0")
            dialog.ok()

        monkeypatch.setattr(simpledialog.Dialog, "wait_window", save)
        saved = preferences.edit_thresholds(root, load_thresholds())
        assert load_thresholds() == saved == WarningThresholds(8.5, 0, 14)

        def cancel(dialog, window):
            assert (dialog.size.get(), dialog.annotations.get(), dialog.max_pdfs.get()) == ("8.5", "0", "14")
            dialog.max_pdfs.delete(0, "end")
            dialog.cancel()

        monkeypatch.setattr(simpledialog.Dialog, "wait_window", cancel)
        assert preferences.edit_thresholds(root, load_thresholds()) is None
        assert load_thresholds() == saved
    finally:
        root.destroy()
