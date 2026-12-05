import json
from pathlib import Path
from types import SimpleNamespace

import pytest

from docx_table_converter import batch


@pytest.fixture
def paths(tmp_path, monkeypatch):
    root = tmp_path / "input"
    root.mkdir()

    reference = tmp_path / "reference.docx"
    reference.write_bytes(b"reference")

    output = tmp_path / "output"
    reports = tmp_path / "reports"

    def plan(source, profile):
        if source.stem == "bad":
            raise ValueError(
                "Unsupported document"
            )

        return SimpleNamespace(
            tables=(1, 2),
            sections=("Overview",),
        )

    def convert(
        source,
        ref,
        destination,
        *,
        profile,
    ):
        assert ref == reference

        plan(source, profile)

        destination.write_bytes(b"verified")

        return {
            "validation": {
                "status": "REVIEW",
                "counts": {
                    "PASS": 23,
                    "FAIL": 0,
                    "REVIEW": 3,
                },
            },
        }

    monkeypatch.setattr(
        batch, "plan_profile", plan
    )

    monkeypatch.setattr(
        batch, "run_profile", convert
    )

    return root, output, reference, reports


def add(root, name):
    path = root / name

    path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    path.write_bytes(b"source")

    return path


def test_discovery(paths):
    root, _, ref, _ = paths

    add(root, "z.DOCX")
    add(root, "a.docx")
    add(root, "nested/b.docx")
    add(root, "~$lock.docx")
    add(root, "notes.txt")

    (root / "link.docx").symlink_to(ref)

    assert [
        p.name
        for p in batch.discover(
            root, ref, False
        )
    ] == [
        "a.docx",
        "z.DOCX",
    ]

    assert [
        p.relative_to(root).as_posix()
        for p in batch.discover(
            root, ref, True
        )
    ] == [
        "a.docx",
        "nested/b.docx",
        "z.DOCX",
    ]


def test_dry_run(paths):
    root, output, _, reports = paths

    add(root, "good.docx")
    add(root, "bad.docx")

    result = batch.run_batch(
        *paths,
        dry_run=True,
    )

    assert result["counts"] == {
        "READY": 1,
        "CONVERTED": 0,
        "FAILED": 1,
        "SKIPPED": 0,
    }

    assert result["summary_path"] is None

    assert not output.exists()
    assert not reports.exists()


def test_batch_failure_isolation(paths):
    root, output, _, reports = paths

    original = add(
        root, "nested/good.docx"
    )

    add(root, "bad.docx")

    result = batch.run_batch(
        *paths,
        recursive=True,
    )

    assert result["counts"] == {
        "READY": 0,
        "CONVERTED": 1,
        "FAILED": 1,
        "SKIPPED": 0,
    }

    assert original.read_bytes() == b"source"

    assert (
        output / "nested/good.docx"
    ).read_bytes() == b"verified"

    assert not (
        output / "bad.docx"
    ).exists()

    report = json.loads(
        (
            reports / "nested/good.docx.json"
        ).read_text()
    )

    assert (
        report["result"]["validation"]["status"]
        == "REVIEW"
    )

    assert json.loads(
        (
            reports / "bad.docx.json"
        ).read_text()
    )["status"] == "FAILED"

    assert json.loads(
        Path(
            result["summary_path"]
        ).read_text()
    ) == result


def test_skip_existing(paths):
    root, output, _, reports = paths

    add(root, "a.docx")
    add(root, "b.docx")

    existing = add(output, "a.docx")
    previous = add(reports, "b.docx.json")

    result = batch.run_batch(*paths)

    assert result["counts"]["SKIPPED"] == 2

    assert existing.read_bytes() == b"source"
    assert previous.read_bytes() == b"source"

    assert not (
        output / "b.docx"
    ).exists()


def test_report_failure(paths, monkeypatch):
    root, output, _, _ = paths

    add(root, "a.docx")

    original = batch.write_json

    def write(path, data):
        if path.name == "a.docx.json":
            raise OSError(
                "Report unavailable"
            )

        original(path, data)

    monkeypatch.setattr(
        batch, "write_json", write
    )

    result = batch.run_batch(*paths)

    entry = result["documents"][0]

    assert entry["status"] == "FAILED"
    assert entry["published"] is True

    assert (
        "Report unavailable"
        in entry["report_error"]
    )

    assert (
        output / "a.docx"
    ).read_bytes() == b"verified"


def test_overlap(paths):
    root, _, ref, reports = paths

    with pytest.raises(
        ValueError,
        match="non-overlapping",
    ):
        batch.run_batch(
            root,
            root / "output",
            ref,
            reports,
        )


def test_symlink_destination(paths):
    root, output, _, _ = paths

    add(root, "nested/a.docx")

    output.mkdir()

    (output / "nested").symlink_to(
        root / "nested",
        target_is_directory=True,
    )

    result = batch.run_batch(
        *paths,
        recursive=True,
    )

    assert result["counts"]["FAILED"] == 1

    assert (
        root / "nested/a.docx"
    ).read_bytes() == b"source"


def test_empty(paths):
    with pytest.raises(
        ValueError,
        match="No eligible",
    ):
        batch.run_batch(*paths)


def test_collision(paths):
    root, _, _, _ = paths

    add(root, "a.docx")
    add(root, "A.DOCX")

    if len(list(root.iterdir())) != 2:
        pytest.skip(
            "Case-insensitive filesystem"
        )

    with pytest.raises(
        ValueError,
        match="collision",
    ):
        batch.run_batch(*paths)


def test_cli(paths, capsys):
    root, output, ref, reports = paths

    add(root, "good.docx")

    args = [
        "--input-dir", str(root),
        "--output-dir", str(output),
        "--reference", str(ref),
        "--report-dir", str(reports),
        "--profile", batch.PROFILE_NAME,
        "--dry-run",
    ]

    assert batch.main(args) == 0

    assert (
        "READY"
        in capsys.readouterr().out
    )

    add(root, "bad.docx")

    assert batch.main(args) == 1

    assert (
        "FAILED"
        in capsys.readouterr().out
    )


def test_unified_cli_dispatch(monkeypatch):
    from docx_table_converter import cli

    def handler(argv, *, prog):
        assert argv == ["--dry-run"]
        assert prog == "docx-table-converter batch"

        return 0

    monkeypatch.setattr(
        batch, "main", handler
    )

    assert cli.main([
        "batch", "--dry-run"
    ]) == 0
