from types import SimpleNamespace

import pytest

from docx_table_converter.gui import tasks


@pytest.fixture
def values(tmp_path):
    ref = tmp_path / "reference.docx"

    ref.write_bytes(b"reference")

    return {
        "source": str(tmp_path / "source.docx"),
        "reference": str(ref),
        "output": str(tmp_path / "output" / "source.docx"),
        "input_dir": str(tmp_path / "input"),
        "output_dir": str(tmp_path / "output"),
        "report_dir": str(tmp_path / "reports"),
    }


def test_single_preflight(values, monkeypatch):
    def plan(source, profile):
        assert str(source) == values["source"]

        assert profile == tasks.PROFILE_NAME

        return SimpleNamespace(
            profile=profile,
            tables=(1, 2),
            sections=("Overview",),
            conversion_options=lambda: {
                "update_toc": True
            },
        )

    monkeypatch.setattr(
        tasks, "plan_profile", plan
    )

    message, result = tasks.execute(
        "single",
        values,
        dry_run=True,
    )

    assert "no files written" in message

    assert result["tables"] == [1, 2]


def test_single_conversion(values, monkeypatch):
    def convert(**kwargs):
        assert str(
            kwargs["output"]
        ) == values["output"]

        assert (
            kwargs["profile"]
            == tasks.PROFILE_NAME
        )

        return {
            "validation": {
                "status": "REVIEW"
            }
        }

    monkeypatch.setattr(
        tasks,
        "run_profile",
        convert,
    )

    message, result = tasks.execute(
        "single", values
    )

    assert "REVIEW" in message

    assert (
        result["validation"]["status"]
        == "REVIEW"
    )


@pytest.mark.parametrize(
    "dry_run", [True, False]
)
def test_batch(values, monkeypatch, dry_run):
    def batch(**kwargs):
        assert kwargs["dry_run"] == dry_run

        assert kwargs["recursive"] is True

        assert str(
            kwargs["report_dir"]
        ) == values["report_dir"]

        return {
            "counts": {
                "FAILED": 1,
                "CONVERTED": 0,
            }
        }

    monkeypatch.setattr(
        tasks, "run_batch", batch
    )

    message, result = tasks.execute(
        "batch",
        values,
        dry_run=dry_run,
        recursive=True,
    )

    assert "failed 1" in message

    assert (
        result["counts"]["FAILED"] == 1
    )


def test_missing_path(values):
    values["output"] = ""

    with pytest.raises(
        ValueError,
        match="Missing output",
    ):
        tasks.execute("single", values)


def test_backend_error(values, monkeypatch):
    def fail(**kwargs):
        raise ValueError(
            "Unsupported layout"
        )

    monkeypatch.setattr(
        tasks, "run_profile", fail
    )

    with pytest.raises(
        ValueError,
        match="Unsupported layout",
    ):
        tasks.execute("single", values)


@pytest.mark.parametrize(
    "value,expected",
    [(None, False), (True, True), (False, False), ("true", False), (1, False)],
    ids=["missing", "enabled", "disabled", "string", "integer"],
)
def test_overview_validation_authorization(tmp_path, monkeypatch, value, expected):
    source = tmp_path / "source.docx"
    converted = tmp_path / "converted.docx"
    source.write_bytes(b"source fixture")
    converted.write_bytes(b"converted fixture")
    values = {
        "source": str(source),
        "converted": str(converted),
        "sap_cover": True,
        "sap_toc": False,
    }
    if value is not None:
        values["sap_overview"] = value

    calls = []

    def validate(src, dst, **options):
        assert (src, dst) == (source, converted)
        assert options == {
            "sap_cover": True,
            "sap_toc": False,
            "sap_overview": expected,
            "sap_records": False,
            "sap_story": False,
            "sap_presentation": False,
        }
        assert options["sap_overview"] is expected
        calls.append(options)
        return {"status": "REVIEW", "counts": {"PASS": 1, "FAIL": 0, "REVIEW": 1}}

    monkeypatch.setattr(tasks, "validate", validate)
    message, result = tasks.execute("validate", values)
    assert len(calls) == 1
    assert "REVIEW" in message
    assert result["status"] == "REVIEW"
    assert source.read_bytes() == b"source fixture"
    assert converted.read_bytes() == b"converted fixture"
