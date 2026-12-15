from pathlib import Path

import pytest
from docx import Document

from docx_table_converter.gui import tasks


@pytest.fixture
def documents(tmp_path):
    source = tmp_path / "source.docx"
    converted = tmp_path / "converted.docx"

    document = Document()
    document.add_paragraph("Example content")
    document.save(source)

    converted.write_bytes(source.read_bytes())

    return {
        "source": str(source),
        "converted": str(converted),
    }


def test_analyze_read_only(documents):
    source = Path(documents["source"])

    original = source.read_bytes()

    message, result = tasks.execute("analyze", documents)

    assert "Analysis complete" in message
    assert result["top_level_tables"] == 0
    assert source.read_bytes() == original


@pytest.mark.parametrize(
    "options",
    [
        {},
        {
            "sap_cover": True,
            "sap_toc": True,
        },
    ],
)
def test_validate_options(documents, monkeypatch, options):
    def check(source, converted, **flags):
        assert source == Path(documents["source"])
        assert converted == Path(documents["converted"])

        assert flags == {
            "sap_cover": bool(options),
            "sap_toc": bool(options),
            "sap_overview": False,
            "sap_records": False,
            "sap_story": False,
            "sap_presentation": False,
        }

        return {
            "status": "REVIEW",
            "counts": {
                "PASS": 23,
                "FAIL": 0,
                "REVIEW": 3,
            },
        }

    monkeypatch.setattr(tasks, "validate", check)

    message, result = tasks.execute(
        "validate",
        {**documents, **options},
    )

    assert "REVIEW" in message
    assert result["counts"]["FAIL"] == 0


def test_validate_failed(documents, monkeypatch):
    monkeypatch.setattr(
        tasks,
        "validate",
        lambda *args, **kwargs: {
            "status": "FAIL",
            "counts": {
                "PASS": 22,
                "FAIL": 1,
                "REVIEW": 3,
            },
        },
    )

    message, _ = tasks.execute("validate", documents)

    assert "Validation: FAIL" in message
    assert "1 failed" in message


@pytest.mark.parametrize(
    "mode,key",
    [
        ("analyze", "source"),
        ("validate", "converted"),
    ],
)
def test_missing_document(documents, mode, key):
    documents[key] = ""

    with pytest.raises(
        ValueError,
        match=f"Missing {key}",
    ):
        tasks.execute(mode, documents)


def test_invalid_document(documents):
    documents["source"] += ".txt"

    with pytest.raises(
        ValueError,
        match="Invalid source DOCX",
    ):
        tasks.execute("analyze", documents)


def test_validate_read_only(documents):
    source = Path(documents["source"])
    converted = Path(documents["converted"])

    original_source = source.read_bytes()
    original_converted = converted.read_bytes()

    message, result = tasks.execute("validate", documents)

    assert result["integrity_passed"] is True
    assert result["counts"]["FAIL"] == 0
    assert "REVIEW" in message

    assert source.read_bytes() == original_source
    assert converted.read_bytes() == original_converted
