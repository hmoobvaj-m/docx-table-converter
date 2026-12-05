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
        "output": str(tmp_path / "output.docx"),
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
