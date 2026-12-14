"""Regression tests for manual conversion error handling."""

from zipfile import BadZipFile

import pytest

from docx_table_converter import converter


@pytest.mark.parametrize(
    "error_type,message",
    [
        (
            ValueError,
            "Unsupported SAP cover layout: test",
        ),
        (
            BadZipFile,
            "Invalid ZIP archive.",
        ),
        (
            OSError,
            "Unable to read source document.",
        ),
        (
            RuntimeError,
            "Unexpected processing failure.",
        ),
    ],
)
def test_manual_conversion_reports_original_error(
    monkeypatch,
    tmp_path,
    capsys,
    error_type,
    message,
):
    source = tmp_path / "source.docx"
    reference = tmp_path / "reference.docx"
    output = tmp_path / "converted.docx"

    def fail_conversion(*args, **kwargs):
        raise error_type(message)

    monkeypatch.setattr(
        converter,
        "convert",
        fail_conversion,
    )

    result = converter.main(
        [
            str(source),
            "--reference",
            str(reference),
            "--output",
            str(output),
            "--tables",
            "1",
            "--normalize-cover",
        ]
    )

    captured = capsys.readouterr()

    assert result == 1
    assert captured.out == ""
    assert captured.err == f"Error: {message}\n"
    assert "Traceback" not in captured.err
    assert "UnboundLocalError" not in captured.err
    assert not output.exists()
