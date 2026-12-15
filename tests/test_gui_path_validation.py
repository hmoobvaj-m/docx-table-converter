import pytest

from docx_table_converter.gui.path_validation import inspect_paths


@pytest.fixture
def paths(tmp_path):
    source = tmp_path / "source.docx"
    reference = tmp_path / "reference.docx"

    source.touch()
    reference.touch()

    root = tmp_path / "input"
    root.mkdir()
    (tmp_path / "converted").mkdir()

    return {
        "source": str(source),
        "reference": str(reference),
        "converted": str(source),
        "output": str(tmp_path / "converted" / "source.docx"),
        "input_dir": str(root),
        "output_dir": str(tmp_path / "out"),
        "report_dir": str(tmp_path / "reports"),
    }


@pytest.mark.parametrize(
    "mode",
    ["single", "batch", "analyze", "validate"],
)
def test_valid(paths, mode):
    feedback = inspect_paths(mode, paths)

    assert all(not item.blocks_run for item in feedback.values())


@pytest.mark.parametrize(
    "value",
    ["", "missing.docx", "wrong.pdf"],
)
def test_source(paths, value, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    paths["source"] = value

    assert inspect_paths(
        "single",
        paths,
    )["source"].blocks_dry_run


def test_input_file(paths):
    paths["input_dir"] = paths["source"]

    assert inspect_paths(
        "batch",
        paths,
    )["input_dir"].blocks_run


def test_output_exists(paths):
    paths["output"] = paths["source"]

    item = inspect_paths("single", paths)["output"]

    assert item.blocks_run
    assert not item.blocks_dry_run


def test_missing_parent(paths):
    paths["output"] = paths["output_dir"] + "/source.docx"

    item = inspect_paths("single", paths)["output"]

    assert item.blocks_run
    assert not item.blocks_dry_run


def test_destination_file(paths):
    paths["output_dir"] = paths["source"]

    assert inspect_paths(
        "batch",
        paths,
    )["output_dir"].blocks_run


def test_parent_file(paths):
    paths["output_dir"] = paths["source"] + "/out"

    assert inspect_paths(
        "batch",
        paths,
    )["output_dir"].blocks_run


def test_overlap(paths):
    paths["output_dir"] = paths["input_dir"] + "/out"

    feedback = inspect_paths("batch", paths)

    assert feedback["input_dir"].blocks_run
    assert feedback["output_dir"].blocks_run


def test_symlink_overlap(paths, tmp_path):
    alias = tmp_path / "alias"

    try:
        alias.symlink_to(
            paths["input_dir"],
            target_is_directory=True,
        )
    except OSError:
        pytest.skip("Directory symlinks unavailable.")

    paths["output_dir"] = str(alias / "out")

    assert inspect_paths(
        "batch",
        paths,
    )["output_dir"].blocks_run


def test_relative(paths, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)

    paths["source"] = "source.docx"

    assert not inspect_paths(
        "single",
        paths,
    )["source"].blocks_run


def test_null(paths):
    paths["source"] = "bad\x00.docx"

    assert inspect_paths(
        "single",
        paths,
    )["source"].blocks_run
