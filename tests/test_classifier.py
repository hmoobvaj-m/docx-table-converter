import pytest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_table_converter.classifier import classify_table
from docx_table_converter.analyzer import analyze


@pytest.mark.parametrize(
    "labels",
    [
        ("Product:", "Level"),
        ("Produkt", "Fokus"),
        ("Authors", "Last Change"),
    ],
)
def test_metadata_candidate(labels):
    table = Document().add_table(rows=2, cols=2)

    for index, label in enumerate(labels):
        table.cell(index, 0).text = label
        table.cell(index, 1).text = "Example value"

    result = classify_table(table._tbl)

    assert result["kind"] == "LABEL_VALUE"
    assert result["strategy"] == "numbered_categories"
    assert result["requires_review"] is True


def test_unknown_two_columns():
    table = Document().add_table(rows=2, cols=2)

    table.cell(0, 0).text = "Open the app"
    table.cell(0, 1).text = "Instructions"

    assert classify_table(table._tbl)["kind"] == "UNKNOWN"


def test_empty_value():
    table = Document().add_table(rows=2, cols=2)

    table.cell(0, 0).text = "Product"
    table.cell(1, 0).text = "Level"
    table.cell(0, 1).text = "S/4HANA"

    assert classify_table(table._tbl)["kind"] == "UNKNOWN"


def test_single_column():
    table = Document().add_table(rows=2, cols=1)

    assert classify_table(table._tbl)["kind"] == "SINGLE_COLUMN"


def test_header_table():
    table = Document().add_table(rows=2, cols=3)

    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))

    assert classify_table(table._tbl)["kind"] == "DATA_TABLE"


def test_merged_table():
    table = Document().add_table(rows=2, cols=2)

    table.cell(0, 0).merge(table.cell(0, 1))

    assert classify_table(table._tbl)["kind"] == "COMPLEX"


def test_nested_table():
    table = Document().add_table(rows=1, cols=1)

    table.cell(0, 0).add_table(rows=1, cols=1)

    assert classify_table(table._tbl)["kind"] == "COMPLEX"


def test_analysis_integration(tmp_path):
    path = tmp_path / "source.docx"

    doc = Document()
    doc.add_table(rows=1, cols=1)
    doc.save(path)

    before = path.read_bytes()

    report = analyze(path)

    assert report["tables"][0]["classification"]["kind"] == "SINGLE_COLUMN"

    assert path.read_bytes() == before


def test_duplicate_labels():
    table = Document().add_table(rows=2, cols=2)

    for row in table.rows:
        row.cells[0].text = "Product"
        row.cells[1].text = "Example value"

    assert classify_table(table._tbl)["kind"] == "UNKNOWN"


def test_disabled_header():
    table = Document().add_table(rows=2, cols=3)

    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "0")

    table.rows[0]._tr.get_or_add_trPr().append(header)

    assert classify_table(table._tbl)["kind"] == "UNKNOWN"


def test_symbol_only_value():
    table = Document().add_table(rows=2, cols=2)

    table.cell(0, 0).text = "Product"
    table.cell(1, 0).text = "Level"
    table.cell(0, 1).text = "S/4HANA"

    symbol = OxmlElement("w:sym")
    symbol.set(qn("w:font"), "Symbol")
    symbol.set(qn("w:char"), "F0AE")

    table.cell(1, 1).paragraphs[0].add_run()._r.append(symbol)

    before = table._tbl.xml

    assert classify_table(table._tbl)["kind"] == "LABEL_VALUE"
    assert table._tbl.xml == before
