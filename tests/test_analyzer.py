from base64 import b64decode
from hashlib import sha256
from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_table_converter.analyzer import analyze

PNG = b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwC"
    "AAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII="
)


def test_inventory_preserves_source(tmp_path):
    path = tmp_path / "source.docx"

    doc = Document()

    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Product"

    p = table.cell(0, 1).paragraphs[0]

    p.add_run("Value ").bold = True

    picture = p.add_run().add_picture(BytesIO(PNG))

    picture._inline.docPr.set("descr", "Example icon")

    symbol = OxmlElement("w:sym")
    symbol.set(qn("w:font"), "Symbol")
    symbol.set(qn("w:char"), "F0AE")

    p.add_run()._r.append(symbol)

    table.cell(1, 0).merge(table.cell(1, 1))

    doc.save(path)

    before = sha256(path.read_bytes()).hexdigest()

    report = analyze(path)

    assert report["top_level_tables"] == 1
    assert report["all_main_document_tables"] == 1

    assert report["tables"][0]["cells_per_row"] == [2, 1]

    assert report["tables"][0]["merge_markers_in_subtree"] == 1

    assert report["drawings"] == report["inline_drawings"] == 1

    assert report["media_files"] == report["symbol_elements"] == 1

    assert list(report["media_sha256"].values()) == [sha256(PNG).hexdigest()]

    assert report["drawing_properties"][0]["description"] == "Example icon"

    assert report["symbols"] == [
        {
            "font": "Symbol",
            "char": "F0AE",
        }
    ]

    assert sha256(path.read_bytes()).hexdigest() == before


def test_nested_tables(tmp_path):
    path = tmp_path / "nested.docx"

    doc = Document()

    outer = doc.add_table(rows=1, cols=1)

    outer.cell(0, 0).add_table(
        rows=1,
        cols=2,
    )

    doc.save(path)

    report = analyze(path)

    assert report["top_level_tables"] == 1
    assert report["all_main_document_tables"] == 2

    assert report["tables"][0]["nested_tables"] == 1
