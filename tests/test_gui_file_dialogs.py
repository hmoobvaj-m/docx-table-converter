"""Regression tests for dialog starting locations."""

from docx_table_converter.gui.file_dialogs import initial_directory


def test_existing_directory(tmp_path):
    assert initial_directory(tmp_path) == str(tmp_path)


def test_existing_file(tmp_path):
    source = tmp_path / "source.docx"
    source.touch()
    assert initial_directory(source) == str(tmp_path)


def test_nonexistent_path(tmp_path):
    target = tmp_path / "missing" / "nested" / "source.docx"
    assert initial_directory(target) == str(tmp_path)


def test_empty_path_uses_fallback(tmp_path):
    assert initial_directory("", fallback=tmp_path) == str(tmp_path)


def test_invalid_path_uses_fallback(tmp_path):
    assert initial_directory(
        "invalid\x00path", fallback=tmp_path
    ) == str(tmp_path)


def test_missing_fallback_directory(tmp_path):
    assert initial_directory(
        "", fallback=tmp_path / "missing"
    ) == str(tmp_path)
