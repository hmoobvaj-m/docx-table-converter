import json
from types import SimpleNamespace

import pytest
from docx import Document

from docx_table_converter import cli


@pytest.mark.parametrize(
    "argv,module,command,forwarded",
    [
        (
            ["analyze", "file.docx", "--json"],
            ".analyze_cli",
            "analyze",
            ["file.docx", "--json"],
        ),
        (
            [
                "convert", "file.docx",
                "--tables", "1", "2",
                "--update-toc",
            ],
            ".converter",
            "convert",
            [
                "file.docx",
                "--tables", "1", "2",
                "--update-toc",
            ],
        ),
        (
            [
                "validate",
                "--source", "a.docx",
                "--converted", "b.docx",
                "--sap-cover",
                "--sap-toc",
            ],
            ".validator",
            "validate",
            [
                "--source", "a.docx",
                "--converted", "b.docx",
                "--sap-cover",
                "--sap-toc",
            ],
        ),
        (
            ["file.DOCX", "--json"],
            ".analyze_cli",
            "analyze",
            ["file.DOCX", "--json"],
        ),
        (
            ["--json", "file.docx"],
            ".analyze_cli",
            "analyze",
            ["--json", "file.docx"],
        ),
    ],
)
def test_dispatch(
    monkeypatch,
    argv,
    module,
    command,
    forwarded,
):
    def handler(args, *, prog):
        assert args == forwarded
        assert prog == (
            f"docx-table-converter {command}"
        )

        return 1

    def load(name, package):
        assert name == module
        assert package == "docx_table_converter"

        return SimpleNamespace(main=handler)

    monkeypatch.setattr(
        cli,
        "import_module",
        load,
    )

    assert cli.main(argv) == 1


def test_root_help(capsys):
    assert cli.main(["--help"]) == 0

    output = capsys.readouterr().out

    assert all(
        command in output
        for command in cli.COMMANDS
    )


def test_no_arguments(capsys):
    assert cli.main([]) == 2

    assert "usage:" in capsys.readouterr().err


def test_unknown_command(capsys):
    with pytest.raises(SystemExit) as exc:
        cli.main(["unknown"])

    assert exc.value.code == 2

    assert (
        "unknown command"
        in capsys.readouterr().err
    )


@pytest.fixture
def document(tmp_path):
    path = tmp_path / "source.docx"

    doc = Document()
    doc.add_paragraph("Original content")
    doc.save(path)

    return path


def test_analyze_json(document, capsys):
    original = document.read_bytes()

    assert cli.main([
        "analyze",
        str(document),
        "--json",
    ]) == 0

    report = json.loads(
        capsys.readouterr().out
    )

    assert report["top_level_tables"] == 0
    assert document.read_bytes() == original


def test_validate_json(
    document,
    tmp_path,
    capsys,
):
    output = tmp_path / "output.docx"
    report = tmp_path / "report.json"

    original = document.read_bytes()
    output.write_bytes(original)

    assert cli.main([
        "validate",
        "--source", str(document),
        "--converted", str(output),
        "--report", str(report),
    ]) == 0

    assert json.loads(
        report.read_text()
    )["integrity_passed"]

    assert (
        "Overall: REVIEW"
        in capsys.readouterr().out
    )

    assert (
        document.read_bytes()
        == output.read_bytes()
        == original
    )


def test_validate_failure(document, tmp_path):
    output = tmp_path / "changed.docx"

    doc = Document(document)
    doc.paragraphs[0].text = "Changed content"
    doc.save(output)

    assert cli.main([
        "validate",
        "--source", str(document),
        "--converted", str(output),
    ]) == 1


def test_command_help(capsys):
    with pytest.raises(SystemExit) as exc:
        cli.main(["validate", "--help"])

    assert exc.value.code == 0

    assert (
        "docx-table-converter validate"
        in capsys.readouterr().out
    )
