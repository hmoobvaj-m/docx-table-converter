import json
from copy import deepcopy

import pytest

from docx_table_converter.gui.results import (
    build_sections,
    load_report,
    save_report,
)


@pytest.fixture
def validation():
    return {
        "status": "REVIEW",
        "integrity_passed": True,
        "counts": {
            "PASS": 23,
            "FAIL": 0,
            "REVIEW": 3,
        },
        "checks": [
            {
                "name": "Drawings",
                "status": "PASS",
                "detail": 224,
            },
        ],
        "alt_text": {
            "described": 187,
            "declared_decorative": 0,
            "missing_description_candidates": [
                {
                    "type": "DrawingML",
                    "id": "293",
                    "name": "Rectangle 124",
                },
            ],
        },
    }


def test_analysis():
    result = build_sections({
        "top_level_tables": 1,
        "paragraphs": 12,
        "tables": [
            {
                "number": 1,
                "classification": {
                    "kind": "LABEL_VALUE",
                },
            },
        ],
        "drawing_properties": [
            {
                "id": "1",
                "description": "Example",
            },
        ],
    })

    assert ("Top-level tables", "1") in result["Summary"][1]
    assert result["Tables"][1][0][1] == "LABEL_VALUE"
    assert result["Drawing descriptions"][1][0][-1] == "Example"


def test_validation(validation):
    original = deepcopy(validation)

    result = build_sections(validation)

    assert ("Integrity passed", "Yes") in result["Summary"][1]
    assert result["Integrity checks"][1][0][1] == "PASS"
    assert result["Alt-text candidates"][1][0][-1] == "Rectangle 124"

    assert validation == original


def test_failure(validation):
    validation.update(
        status="FAIL",
        integrity_passed=False,
    )

    assert (
        "Integrity passed", "No"
    ) in build_sections(validation)["Summary"][1]


def test_conversion(validation):
    result = build_sections({
        "conversion": {
            "converted_tables": 20,
        },
        "validation": validation,
        "sections": ["Overview"],
    })

    assert ("Converted tables", "20") in result["Transformations"][1]
    assert result["Sections"][1] == [("1", "Overview")]
    assert "Integrity checks" in result


def test_preflight():
    result = build_sections({
        "profile": "sap-case-study",
        "tables": [1],
        "conversion_options": {
            "update_toc": True,
        },
    })

    assert ("update toc", "Yes") in result["Options"][1]
    assert "Integrity checks" not in result


def test_batch():
    result = build_sections({
        "counts": {
            "FAILED": 1,
        },
        "documents": [
            {
                "relative_path": "a.docx",
                "status": "FAILED",
                "error": "Unsupported",
            },
        ],
    })

    assert result["Documents"][1][0][-1] == "Unsupported"


def test_individual_report(validation):
    data = {
        "relative_path": "a.docx",
        "status": "CONVERTED",
        "result": {
            "conversion": {},
            "validation": validation,
        },
    }

    assert "Integrity checks" in build_sections(data)

    data.update(
        status="FAILED",
        result=None,
        error="Invalid file",
    )

    assert (
        "Error", "Invalid file"
    ) in build_sections(data)["Summary"][1]


def test_report_roundtrip(tmp_path, validation):
    path = tmp_path / "report.json"

    save_report(path, validation)

    assert load_report(path) == validation

    original = path.read_bytes()

    with pytest.raises(FileExistsError):
        save_report(path, validation)

    assert path.read_bytes() == original

    assert not list(tmp_path.glob(".ada-report-*"))


@pytest.mark.parametrize(
    "content",
    [
        "invalid JSON",
        json.dumps({"unknown": True}),
    ],
)
def test_invalid_report(tmp_path, content):
    path = tmp_path / "invalid.json"

    path.write_text(content)

    with pytest.raises(ValueError):
        load_report(path)


@pytest.mark.parametrize("kind", ["SAP_TOC_LAYOUT", "SAP_MIXED_OVERVIEW_TOC_LAYOUT"])
def test_toc_classification_display(kind):
    data = {
        "top_level_tables": 1,
        "tables": [{
            "number": 1,
            "rows": 1,
            "classification": {"kind": kind, "requires_review": True, "reason": "Verified candidate"},
        }],
    }
    original = deepcopy(data)
    result = build_sections(data)
    assert result["Tables"][1][0] == ("1", kind, "1", "Yes", "Verified candidate")
    assert data == original


def test_overview_transformation_counter_display(validation):
    data = {
        "conversion": {"converted_tables": 2, "overview_pictures_inlined": 1},
        "validation": validation,
    }
    original = deepcopy(data)
    result = build_sections(data)
    assert ("Overview pictures inlined", "1") in result["Transformations"][1]
    assert data == original
