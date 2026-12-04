from base64 import b64decode
from io import BytesIO
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from docx_table_converter.constants import (
    DOCUMENT_PART,
    NS,
    NUMBERING_PART,
)
from docx_table_converter.converter import (
    convert,
    paragraph_payload,
)
from docx_table_converter.package import DocxPackage

PNG = b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwC"
    "AAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII="
)


@pytest.fixture
def reference(tmp_path):
    path = tmp_path / "reference.docx"

    Document().save(path)

    with ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}

    parts[NUMBERING_PART] = f"""
        <w:numbering xmlns:w="{NS['w']}">
            <w:abstractNum w:abstractNumId="15">
                <w:lvl w:ilvl="0">
                    <w:start w:val="1"/>
                    <w:numFmt w:val="decimal"/>
                    <w:lvlText w:val="%1."/>
                    <w:lvlJc w:val="left"/>
                    <w:pPr>
                        <w:ind w:left="720" w:hanging="360"/>
                    </w:pPr>
                </w:lvl>
                <w:lvl w:ilvl="1">
                    <w:start w:val="1"/>
                    <w:numFmt w:val="bullet"/>
                    <w:lvlText w:val="&#xF0B7;"/>
                    <w:lvlJc w:val="left"/>
                    <w:pPr>
                        <w:ind w:left="1440" w:hanging="360"/>
                    </w:pPr>
                    <w:rPr>
                        <w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>
                    </w:rPr>
                </w:lvl>
            </w:abstractNum>
            <w:num w:numId="1">
                <w:abstractNumId w:val="15"/>
            </w:num>
        </w:numbering>
    """.encode()

    with ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    return path


def add_metadata(doc):
    table = doc.add_table(rows=2, cols=2)

    table.cell(0, 0).text = "Product"

    p = table.cell(0, 1).paragraphs[0]

    p.add_run("S/4HANA ").bold = True

    picture = p.add_run().add_picture(BytesIO(PNG))

    picture._inline.docPr.set("descr", "Example icon")

    symbol = OxmlElement("w:sym")

    symbol.set(qn("w:font"), "Symbol")

    symbol.set(qn("w:char"), "F0AE")

    p.add_run()._r.append(symbol)

    table.cell(0, 1).add_paragraph("Global Bike")

    table.cell(1, 0).text = "Level"
    table.cell(1, 1).text = "Beginner"

    return table


@pytest.fixture
def source(tmp_path):
    path = tmp_path / "source.docx"

    doc = Document()

    doc.add_paragraph("Before")

    add_metadata(doc)

    doc.add_paragraph("Between")

    doc.add_table(rows=1, cols=1).cell(0, 0).text = "Untouched"

    add_metadata(doc)

    doc.add_paragraph("After")

    doc.save(path)

    return path


def test_selective_conversion(source, reference, tmp_path):
    output = tmp_path / "converted.docx"

    original = source.read_bytes()
    reference_original = reference.read_bytes()

    result = convert(source, reference, output, [1])

    assert result["converted_tables"] == 1
    assert result["remaining_top_level_tables"] == 2
    assert result["media_files_verified"] == 1

    assert source.read_bytes() == original

    assert reference.read_bytes() == reference_original

    with (
        DocxPackage(source) as before,
        DocxPackage(output) as after,
    ):
        old = before.xml(DOCUMENT_PART)
        new = after.xml(DOCUMENT_PART)

        assert paragraph_payload(old) == paragraph_payload(new)

        assert before.media_hashes() == after.media_hashes()

        assert old.xpath(
            "//w:tbl[2]/w:tr/w:tc//w:t/text()",
            namespaces=NS,
        ) == ["Untouched"]

        assert (
            len(
                new.xpath(
                    "/w:document/w:body/w:tbl",
                    namespaces=NS,
                )
            )
            == 2
        )

        assert new.xpath(
            "/w:document/w:body/w:p/w:pPr/w:numPr/w:ilvl/@w:val",
            namespaces=NS,
        ) == ["0", "1", "1", "0", "1"]

        assert new.xpath(
            "//wp:docPr/@descr",
            namespaces=NS,
        ) == [
            "Example icon",
            "Example icon",
        ]

        for name in before.parts:
            if name not in {
                DOCUMENT_PART,
                NUMBERING_PART,
            }:
                assert before.digest(name) == after.digest(name)

        old_table = old.xpath(
            "/w:document/w:body/w:tbl",
            namespaces=NS,
        )[1]

        new_table = new.xpath(
            "/w:document/w:body/w:tbl",
            namespaces=NS,
        )[0]

        assert etree.tostring(old_table, method="c14n") == etree.tostring(
            new_table, method="c14n"
        )

    assert len(Document(output).tables) == 2


def test_multiple_independent_lists(source, reference, tmp_path):
    output = tmp_path / "converted.docx"

    convert(source, reference, output, [3, 1])

    with DocxPackage(output) as package:
        root = package.xml(DOCUMENT_PART)

        ids = root.xpath(
            "/w:document/w:body/w:p/w:pPr/w:numPr/w:numId/@w:val",
            namespaces=NS,
        )

        assert len(ids) == 10

        assert len(set(ids[:5])) == len(set(ids[5:])) == 1

        assert ids[0] != ids[-1]


@pytest.mark.parametrize(
    "selected",
    [
        [2],
        [1, 2],
        [0],
        [4],
        [1, 1],
        [],
    ],
)
def test_rejects_unsupported_selection(source, reference, tmp_path, selected):
    output = tmp_path / "converted.docx"

    with pytest.raises(ValueError):
        convert(source, reference, output, selected)

    assert not output.exists()


def test_no_overwrite(source, reference, tmp_path):
    output = tmp_path / "converted.docx"

    output.write_bytes(b"existing")

    with pytest.raises(
        ValueError,
        match="new file",
    ):
        convert(source, reference, output, [1])

    assert output.read_bytes() == b"existing"


def test_existing_numbering_requires_review(source, reference, tmp_path):
    doc = Document(source)

    p = doc.tables[0].cell(0, 1).paragraphs[0]

    p._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 1

    doc.save(source)

    output = tmp_path / "converted.docx"

    with pytest.raises(
        ValueError,
        match="Existing numbering",
    ):
        convert(source, reference, output, [1])

    assert not output.exists()
