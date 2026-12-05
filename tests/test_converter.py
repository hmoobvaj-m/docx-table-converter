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


def add_sap_cover(doc):
    from docx.enum.style import WD_STYLE_TYPE

    for name in ("Heading2Cover", "Text2Cover"):
        if name not in doc.styles:
            doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)

    table = doc.add_table(rows=1, cols=3)

    metadata, motivation, prerequisites = table.rows[0].cells

    categories = [
        ("Product", "S/4HANA 2023"),
        ("Level", "Beginner"),
        ("Focus", "Sales and Distribution"),
    ]

    for index, (label, value) in enumerate(categories):
        if index == 0:
            p = metadata.paragraphs[0]
        else:
            p = metadata.add_paragraph()

        p.style = "Heading2Cover"
        p.add_run(label)

        metadata.add_paragraph(value, style="Text2Cover")

        metadata.add_paragraph(style="Text2Cover")

    p = motivation.paragraphs[0]
    p.style = "Heading2Cover"
    p.add_run("MOTIVATION")

    motivation.add_paragraph(
        "Original motivation.",
        style="Text2Cover",
    )

    p = prerequisites.paragraphs[0]
    p.style = "Heading2Cover"
    p.add_run("PREREQUISITES")

    prerequisites.add_paragraph(
        "Original prerequisites.",
        style="Text2Cover",
    )

    prerequisites.add_paragraph(
        "NOTES",
        style="Heading2Cover",
    )

    prerequisites.add_paragraph(
        "Original notes.",
        style="Text2Cover",
    )

    return table


@pytest.fixture
def cover_source(tmp_path):
    path = tmp_path / "cover.docx"

    doc = Document()
    doc.add_paragraph("Before cover")

    add_sap_cover(doc)

    doc.add_table(rows=1, cols=1).cell(0, 0).text = "Untouched"

    doc.save(path)

    return path


def test_sap_cover_conversion(cover_source, reference, tmp_path):
    output = tmp_path / "converted_cover.docx"

    original = cover_source.read_bytes()

    result = convert(
        cover_source,
        reference,
        output,
        [1],
    )

    assert result["converted_tables"] == 1
    assert result["removed_empty_paragraphs"] == 3
    assert result["remaining_top_level_tables"] == 1
    assert cover_source.read_bytes() == original

    doc = Document(output)

    assert [p.text for p in doc.paragraphs] == [
        "Before cover",
        "Product",
        "S/4HANA 2023",
        "Level",
        "Beginner",
        "Focus",
        "Sales and Distribution",
        "MOTIVATION",
        "Original motivation.",
        "PREREQUISITES",
        "Original prerequisites.",
        "NOTES",
        "Original notes.",
    ]

    with DocxPackage(output) as package:
        root = package.xml(DOCUMENT_PART)

        levels = root.xpath(
            "/w:document/w:body/w:p/w:pPr/" "w:numPr/w:ilvl/@w:val",
            namespaces=NS,
        )

        assert levels == [
            "0",
            "1",
            "0",
            "1",
            "0",
            "1",
        ]

    assert doc.tables[0].cell(0, 0).text == "Untouched"


def test_cover_preserves_image_only_paragraph(cover_source, reference, tmp_path):
    doc = Document(cover_source)

    metadata = doc.tables[0].cell(0, 0)

    picture = metadata.paragraphs[2].add_run().add_picture(BytesIO(PNG))

    picture._inline.docPr.set("descr", "Original cover icon")

    doc.save(cover_source)

    output = tmp_path / "cover_with_image.docx"

    result = convert(
        cover_source,
        reference,
        output,
        [1],
    )

    assert result["removed_empty_paragraphs"] == 2
    assert result["media_files_verified"] == 1

    with (
        DocxPackage(cover_source) as before,
        DocxPackage(output) as after,
    ):
        assert before.media_hashes() == after.media_hashes()

        assert after.xml(DOCUMENT_PART).xpath(
            "//wp:docPr/@descr",
            namespaces=NS,
        ) == ["Original cover icon"]


def test_cover_preserves_nonvisual_markup(cover_source, reference, tmp_path):
    doc = Document(cover_source)

    p = doc.tables[0].cell(0, 0).paragraphs[2]

    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), "100")
    start.set(qn("w:name"), "PreservedBookmark")

    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "100")

    p._p.append(start)
    p._p.append(end)

    doc.save(cover_source)

    output = tmp_path / "cover_with_bookmark.docx"

    result = convert(
        cover_source,
        reference,
        output,
        [1],
    )

    assert result["removed_empty_paragraphs"] == 2

    with DocxPackage(output) as package:
        root = package.xml(DOCUMENT_PART)

        assert root.xpath(
            "//w:bookmarkStart/@w:name",
            namespaces=NS,
        ) == ["PreservedBookmark"]

        assert root.xpath(
            "//w:bookmarkEnd/@w:id",
            namespaces=NS,
        ) == ["100"]


def test_cover_preserves_layout_properties(cover_source, reference, tmp_path):
    doc = Document(cover_source)

    p = doc.tables[0].cell(0, 0).paragraphs[2]

    p.paragraph_format.page_break_before = True

    doc.save(cover_source)

    output = tmp_path / "cover_with_break.docx"

    result = convert(
        cover_source,
        reference,
        output,
        [1],
    )

    assert result["removed_empty_paragraphs"] == 2

    with DocxPackage(output) as package:
        root = package.xml(DOCUMENT_PART)

        assert (
            len(
                root.xpath(
                    "//w:pPr/w:pageBreakBefore",
                    namespaces=NS,
                )
            )
            == 1
        )


def test_cover_normalization_integration(
    cover_source, reference, tmp_path, monkeypatch
):
    from docx_table_converter import converter
    from docx_table_converter.constants import w_tag

    calls = []

    def mock_normalize(root):
        calls.append(True)

        body = root.find(w_tag("body"))

        paragraph = etree.Element(w_tag("p"))
        run = etree.SubElement(paragraph, w_tag("r"))

        etree.SubElement(run, w_tag("t")).text = "Normalization integration marker"

        body.insert(0, paragraph)

        return {"cover_shapes_normalized": 2}

    monkeypatch.setattr(
        converter,
        "normalize_cover",
        mock_normalize,
    )

    output = tmp_path / "normalized.docx"

    result = converter.convert(
        cover_source,
        reference,
        output,
        [1],
        normalize_cover_layout=True,
    )

    assert calls == [True]
    assert result["cover_shapes_normalized"] == 2

    assert Document(output).paragraphs[0].text == ("Normalization integration marker")


def test_cover_normalization_disabled_by_default(
    cover_source, reference, tmp_path, monkeypatch
):
    from docx_table_converter import converter

    def unexpected_normalization(root):
        pytest.fail("Normalization must not execute by default.")

    monkeypatch.setattr(
        converter,
        "normalize_cover",
        unexpected_normalization,
    )

    output = tmp_path / "standard.docx"

    result = converter.convert(
        cover_source,
        reference,
        output,
        [1],
    )

    assert output.exists()
    assert "cover_shapes_normalized" not in result


def add_instructional_table(doc, width=3):
    from docx.enum.style import WD_STYLE_TYPE

    if "Margin" not in doc.styles:
        doc.styles.add_style("Margin", WD_STYLE_TYPE.PARAGRAPH)

    table = doc.add_table(rows=4, cols=width)

    # First row: introductory graphic and step heading.
    heading = table.rows[0].cells[1].merge(table.rows[0].cells[-1])

    heading.text = "Step 1: Create Customer"
    heading.paragraphs[0].style = "Heading 1"

    run = table.rows[0].cells[0].paragraphs[0].add_run()

    picture = run.add_picture(BytesIO(PNG))

    picture._inline.docPr.set("descr", "Original instructional graphic")

    # Synthetic inline compatibility representation.
    mc = "http://schemas.openxmlformats.org/" "markup-compatibility/2006"

    wps = "http://schemas.microsoft.com/office/" "word/2010/wordprocessingShape"

    wrapper = etree.Element(
        f"{{{mc}}}AlternateContent",
        nsmap={
            "mc": mc,
            "wps": wps,
            "v": NS["v"],
        },
    )

    choice = etree.SubElement(
        wrapper,
        f"{{{mc}}}Choice",
        Requires="wps",
    )

    choice.append(run._r.find(qn("w:drawing")))

    fallback = etree.SubElement(
        wrapper,
        f"{{{mc}}}Fallback",
    )

    pict = etree.SubElement(fallback, qn("w:pict"))

    etree.SubElement(pict, f"{{{NS['v']}}}rect")

    run._r.append(wrapper)

    main_values = [
        "Task Create customer",
        "Enter reconciliation account 1200000.",
        "Enter company code.",
    ]

    margin_values = [
        "Time 10 min",
        "110000",
        "US00",
    ]

    for index, row in enumerate(table.rows[1:]):
        main = row.cells[0].merge(row.cells[1])

        margin = row.cells[2]

        main.text = main_values[index]
        margin.text = margin_values[index]

        if index >= 1:
            margin.paragraphs[0].style = "Margin"

        if index == 1:
            margin.add_paragraph("001", style="Margin")

        if index >= 1:
            margin.add_paragraph(style="Margin")

        if width == 4:
            row._tr.remove(row._tr.tc_lst[-1])

            omitted = OxmlElement("w:gridAfter")

            omitted.set(qn("w:val"), "1")

            row._tr.get_or_add_trPr().append(omitted)

    return table


@pytest.mark.parametrize("width", [3, 4])
def test_instructional_conversion(reference, tmp_path, width):
    from docx_table_converter.converter import signature

    source = tmp_path / "instructional.docx"
    output = tmp_path / "converted.docx"

    doc = Document()
    add_instructional_table(doc, width)
    doc.save(source)

    original = source.read_bytes()

    result = convert(source, reference, output, [1])

    assert result["converted_tables"] == 1
    assert result["remaining_top_level_tables"] == 0
    assert result["removed_empty_paragraphs"] == 2
    assert result["media_files_verified"] == 1

    assert source.read_bytes() == original

    converted = Document(output)

    assert [p.text for p in converted.paragraphs if p.text] == [
        "Step 1: Create Customer",
        "Task Create customer",
        "Time 10 min",
        "Enter reconciliation account 1200000.",
        "110000",
        "001",
        "Enter company code.",
        "US00",
    ]

    assert len(converted.tables) == 0

    with (
        DocxPackage(source) as before,
        DocxPackage(output) as after,
    ):
        original_root = before.xml(DOCUMENT_PART)
        root = after.xml(DOCUMENT_PART)
        numbering = after.xml(NUMBERING_PART)

        assert before.media_hashes() == after.media_hashes()

        wrappers = './/*[local-name()="AlternateContent"]'

        assert [signature(node) for node in original_root.xpath(wrappers)] == [
            signature(node) for node in root.xpath(wrappers)
        ]

        assert root.xpath(
            "//wp:docPr/@descr",
            namespaces=NS,
        ) == ["Original instructional graphic"]

        numbered = root.xpath(
            "/w:document/w:body/w:p[w:pPr/w:numPr]",
            namespaces=NS,
        )

        assert len(numbered) == 3

        ids = root.xpath(
            "//w:pPr/w:numPr/w:numId/@w:val",
            namespaces=NS,
        )

        levels = root.xpath(
            "//w:pPr/w:numPr/w:ilvl/@w:val",
            namespaces=NS,
        )

        assert levels == ["0", "0", "0"]

        assert ids[0] == ids[1]
        assert ids[1] != ids[2]

        for num_id in set(ids):
            abstract_id = numbering.xpath(
                f"./w:num[@w:numId='{num_id}']" "/w:abstractNumId/@w:val",
                namespaces=NS,
            )[0]

            definition = numbering.xpath(
                f"./w:abstractNum" f"[@w:abstractNumId='{abstract_id}']",
                namespaces=NS,
            )[0]

            assert definition.xpath(
                "./w:lvl/w:numFmt/@w:val",
                namespaces=NS,
            ) == ["bullet"]

            assert definition.xpath(
                "./w:multiLevelType/@w:val",
                namespaces=NS,
            ) == ["singleLevel"]


def test_instructional_preserves_page_break(reference, tmp_path):
    source = tmp_path / "page_break.docx"
    output = tmp_path / "converted.docx"

    doc = Document()

    table = add_instructional_table(doc)

    paragraph = table.rows[2].cells[2].paragraphs[-1]

    paragraph.paragraph_format.page_break_before = True

    doc.save(source)

    result = convert(source, reference, output, [1])

    assert result["removed_empty_paragraphs"] == 1

    with DocxPackage(output) as package:
        root = package.xml(DOCUMENT_PART)

        assert (
            len(
                root.xpath(
                    "//w:pPr/w:pageBreakBefore",
                    namespaces=NS,
                )
            )
            == 1
        )


def test_instructional_rejects_unsafe_wrapper(reference, tmp_path):
    source = tmp_path / "unsupported.docx"
    output = tmp_path / "converted.docx"

    doc = Document()

    table = add_instructional_table(doc)

    choice = etree.XPath(
        './/*[local-name()="AlternateContent"]' '/*[local-name()="Choice"]'
    )(table._tbl)[0]

    choice.append(OxmlElement("w:r"))

    doc.save(source)

    with pytest.raises(
        ValueError,
        match="Unsupported instructional compatibility wrapper",
    ):
        convert(source, reference, output, [1])

    assert not output.exists()


def add_section_table(doc, overview=True):
    table = doc.add_table(
        rows=4 if overview else 3,
        cols=3,
    )

    heading = table.rows[0].cells[1].merge(table.rows[0].cells[2])

    heading.text = "Process Overview" if overview else "SD Challenge"

    heading.paragraphs[0].style = "Heading 1"

    main = table.rows[1].cells[0].merge(table.rows[1].cells[1])

    main.text = "Learning Objective Understand the process."

    table.rows[1].cells[2].text = "Time 120 min"

    if overview:
        main.add_paragraph("Scenario Original scenario.")

        p = main.add_paragraph()

        p.add_run("Employees involved").bold = True
        p.add_run("\tDavid Lopez (East Rep. Miami)")

        main.add_paragraph("\t\t\tMaria Diaz (Sales Person 1)")

        main.add_paragraph()

    content = table.rows[2].cells[0].merge(table.rows[2].cells[2])

    content.text = "Original section content."

    picture = content.add_paragraph().add_run().add_picture(BytesIO(PNG))

    picture._inline.docPr.set("descr", "Original section graphic")

    if overview:
        toc = table.rows[3].cells[0].merge(table.rows[3].cells[2])

        toc.text = "Table of Contents"

        p = toc.add_paragraph()

        begin = OxmlElement("w:fldChar")
        begin.set(qn("w:fldCharType"), "begin")

        p.add_run()._r.append(begin)

        instruction = OxmlElement("w:instrText")
        instruction.text = ' TOC \\o "1-3" \\h '

        p.add_run()._r.append(instruction)

        separator = OxmlElement("w:fldChar")
        separator.set(qn("w:fldCharType"), "separate")

        p.add_run()._r.append(separator)

        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("w:anchor"), "OverviewBookmark")

        run = OxmlElement("w:r")
        value = OxmlElement("w:t")

        value.text = "Process Overview"

        run.append(value)
        hyperlink.append(run)

        p._p.append(hyperlink)

        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")

        toc.add_paragraph().add_run()._r.append(end)

        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), "100")
        start.set(qn("w:name"), "OverviewBookmark")

        bookmark_end = OxmlElement("w:bookmarkEnd")
        bookmark_end.set(qn("w:id"), "100")

        heading.paragraphs[0]._p.append(start)
        heading.paragraphs[0]._p.append(bookmark_end)

    return table


@pytest.mark.parametrize("overview", [True, False])
def test_section_conversion(reference, tmp_path, overview):
    from docx_table_converter.converter import signature

    source = tmp_path / "section.docx"
    output = tmp_path / "converted.docx"

    doc = Document()

    add_section_table(doc, overview)

    doc.save(source)

    original = source.read_bytes()

    result = convert(
        source,
        reference,
        output,
        [1],
    )

    assert result["converted_tables"] == 1
    assert result["remaining_top_level_tables"] == 0
    assert result["media_files_verified"] == 1
    assert source.read_bytes() == original

    expected = 2 if overview else 0

    assert result["section_employee_bullets_created"] == expected

    converted = Document(output)

    if overview:
        paragraphs = [p.text for p in converted.paragraphs]

        index = paragraphs.index("Employees involved")

        assert paragraphs[index : index + 3] == [
            "Employees involved",
            "David Lopez (East Rep. Miami)",
            "Maria Diaz (Sales Person 1)",
        ]

    with (
        DocxPackage(source) as before,
        DocxPackage(output) as after,
    ):
        old = before.xml(DOCUMENT_PART)
        new = after.xml(DOCUMENT_PART)

        assert before.media_hashes() == after.media_hashes()

        # Preserve fields, bookmarks, links and image XML.
        for expression in (
            "//w:fldChar",
            "//w:instrText",
            "//w:hyperlink",
            "//w:bookmarkStart",
            "//w:bookmarkEnd",
            "//wp:inline",
        ):
            assert [
                signature(node)
                for node in old.xpath(
                    expression,
                    namespaces=NS,
                )
            ] == [
                signature(node)
                for node in new.xpath(
                    expression,
                    namespaces=NS,
                )
            ]

        numbered = new.xpath(
            "//w:pPr/w:numPr/w:ilvl/@w:val",
            namespaces=NS,
        )

        assert numbered == ["0"] * expected


def test_section_rejects_unsafe_employee_tabs(reference, tmp_path):
    source = tmp_path / "invalid_section.docx"
    output = tmp_path / "converted.docx"

    doc = Document()

    table = add_section_table(doc)

    paragraph = table.rows[1].cells[0].paragraphs[3]

    paragraph.add_run("\tUnexpected content")

    doc.save(source)

    with pytest.raises(
        ValueError,
        match="Unexpected internal employee tab",
    ):
        convert(
            source,
            reference,
            output,
            [1],
        )

    assert not output.exists()


def test_mixed_cover_and_section_conversion(reference, tmp_path):
    source = tmp_path / "mixed.docx"
    output = tmp_path / "converted.docx"

    doc = Document()

    add_sap_cover(doc)
    add_section_table(doc)

    doc.save(source)

    result = convert(
        source,
        reference,
        output,
        [1, 2],
    )

    assert result["converted_tables"] == 2
    assert result["remaining_top_level_tables"] == 0

    assert result["section_employee_bullets_created"] == 2

    with DocxPackage(output) as package:
        root = package.xml(DOCUMENT_PART)

        levels = root.xpath(
            "//w:pPr/w:numPr/w:ilvl/@w:val",
            namespaces=NS,
        )

        assert levels == [
            "0",
            "1",
            "0",
            "1",
            "0",
            "1",
            "0",
            "0",
        ]


def test_pagination_integration(reference, tmp_path, monkeypatch):
    from docx_table_converter import converter
    from docx_table_converter.constants import w_tag
    from docx_table_converter.pagination import (
        normalize_pagination,
    )

    source = tmp_path / "source.docx"
    output = tmp_path / "normalized.docx"

    doc = Document()
    add_sap_cover(doc)
    doc.save(source)

    calls = []

    def tracked_normalization(root):
        calls.append(True)

        assert not list(root.iter(w_tag("tbl")))

        return normalize_pagination(root)

    monkeypatch.setattr(
        converter,
        "normalize_pagination",
        tracked_normalization,
    )

    result = converter.convert(
        source,
        reference,
        output,
        [1],
        normalize_pagination_layout=True,
    )

    assert calls == [True]
    assert output.exists()

    assert result["pagination_boundaries_normalized"] == 0


def test_pagination_disabled_by_default(cover_source, reference, tmp_path, monkeypatch):
    from docx_table_converter import converter

    def unexpected_normalization(root):
        pytest.fail("Pagination normalization must be opt-in.")

    monkeypatch.setattr(
        converter,
        "normalize_pagination",
        unexpected_normalization,
    )

    output = tmp_path / "standard.docx"

    result = converter.convert(
        cover_source,
        reference,
        output,
        [1],
    )

    assert output.exists()

    assert "pagination_boundaries_normalized" not in result


def test_pagination_rejects_remaining_tables(cover_source, reference, tmp_path):
    output = tmp_path / "rejected.docx"

    with pytest.raises(
        ValueError,
        match="table-free",
    ):
        convert(
            cover_source,
            reference,
            output,
            [1],
            normalize_pagination_layout=True,
        )

    assert not output.exists()


def test_formatting_integration(cover_source, reference, tmp_path):
    from zipfile import ZipFile

    from docx_table_converter.converter import signature
    from docx_table_converter.formatting import STYLES_PART

    # Create an independent reference fixture.
    formatted_reference = tmp_path / "formatting_reference.docx"

    reference_styles = f"""
        <w:styles xmlns:w="{NS['w']}">
            <w:docDefaults>
                <w:rPrDefault>
                    <w:rPr>
                        <w:sz w:val="24"/>
                        <w:szCs w:val="24"/>
                    </w:rPr>
                </w:rPrDefault>
                <w:pPrDefault>
                    <w:pPr>
                        <w:spacing
                            w:after="160"
                            w:line="278"
                            w:lineRule="auto"/>
                    </w:pPr>
                </w:pPrDefault>
            </w:docDefaults>

            <w:style
                w:type="paragraph"
                w:styleId="Normal">
                <w:rPr>
                    <w:rFonts
                        w:ascii="Arial"
                        w:hAnsi="Arial"/>
                </w:rPr>
            </w:style>

            <w:style
                w:type="paragraph"
                w:styleId="ListParagraph">
                <w:basedOn w:val="Normal"/>
                <w:pPr>
                    <w:contextualSpacing/>
                </w:pPr>
            </w:style>
        </w:styles>
    """.encode()

    original_reference = reference.read_bytes()

    with (
        ZipFile(reference) as source_archive,
        ZipFile(formatted_reference, "w") as target_archive,
    ):
        for info in source_archive.infolist():
            data = (
                reference_styles
                if info.filename == STYLES_PART
                else source_archive.read(info.filename)
            )

            target_archive.writestr(info, data)

    output = tmp_path / "formatted.docx"

    result = convert(
        cover_source,
        formatted_reference,
        output,
        [1],
        normalize_list_formatting=True,
    )

    assert result["formatted_list_paragraphs"] == 6
    assert result["skipped_list_paragraphs"] == 0

    assert reference.read_bytes() == original_reference

    style_id = result["list_style_id"]

    with (
        DocxPackage(cover_source) as before,
        DocxPackage(output) as after,
    ):
        old_styles = before.xml(STYLES_PART)
        new_styles = after.xml(STYLES_PART)

        old_definitions = old_styles.findall(qn("w:style"))
        new_definitions = new_styles.findall(qn("w:style"))

        assert len(new_definitions) == len(old_definitions) + 1

        assert [signature(node) for node in old_definitions] == [
            signature(node) for node in new_definitions[:-1]
        ]

        root = after.xml(DOCUMENT_PART)

        numbered_styles = root.xpath(
            "//w:p[w:pPr/w:numPr]/" "w:pPr/w:pStyle/@w:val",
            namespaces=NS,
        )

        assert numbered_styles == [style_id] * 6

        assert before.media_hashes() == after.media_hashes()

    assert len(Document(output).tables) == 1


def test_multiline_integration(
    reference,
    tmp_path,
):
    source = tmp_path / "multiline.docx"
    standard = tmp_path / "standard.docx"
    normalized = tmp_path / "normalized.docx"

    doc = Document()

    table = add_instructional_table(doc)

    paragraph = table.rows[2].cells[-1].paragraphs[0]

    paragraph.add_run("\n002")

    doc.save(source)

    original = source.read_bytes()

    convert(
        source,
        reference,
        standard,
        [1],
    )

    result = convert(
        source,
        reference,
        normalized,
        [1],
        normalize_multiline=True,
    )

    assert result["multiline_paragraphs_split"] == 1
    assert result["multiline_items_added"] == 1
    assert result["multiline_paragraphs_skipped"] == 0

    assert source.read_bytes() == original

    with (
        DocxPackage(standard) as before,
        DocxPackage(normalized) as after,
    ):
        old = before.xml(DOCUMENT_PART)
        new = after.xml(DOCUMENT_PART)

        assert before.media_hashes() == after.media_hashes()

        assert old.xpath(
            "//w:t/text()",
            namespaces=NS,
        ) == new.xpath(
            "//w:t/text()",
            namespaces=NS,
        )

        old_count = len(
            old.xpath(
                "//w:pPr/w:numPr",
                namespaces=NS,
            )
        )

        new_count = len(
            new.xpath(
                "//w:pPr/w:numPr",
                namespaces=NS,
            )
        )

        assert new_count == old_count + 1

        assert (
            new.xpath(
                "//w:p[w:pPr/w:numPr]/w:r/w:t/text()",
                namespaces=NS,
            ).count("002")
            == 1
        )

    assert len(Document(normalized).tables) == 0


def test_toc_integration(reference, tmp_path):
    from docx.oxml import parse_xml

    from docx_table_converter.fields import (
        ORIGINAL,
        TARGET,
        configure_toc,
    )
    from docx_table_converter.converter import signature

    source = tmp_path / "toc_source.docx"
    standard = tmp_path / "standard.docx"
    output = tmp_path / "toc_configured.docx"

    doc = Document()

    doc.add_heading("Example case study", level=1)

    add_sap_cover(doc)

    heading = doc.add_heading(
        "Process Overview",
        level=2,
    )

    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), "100")
    start.set(qn("w:name"), "OverviewBookmark")

    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "100")

    heading._p.insert(1, start)
    heading._p.append(end)

    toc = parse_xml(f"""
        <w:p xmlns:w="{NS['w']}">
            <w:r>
                <w:fldChar w:fldCharType="begin"/>
            </w:r>
            <w:r>
                <w:instrText xml:space="preserve"> {ORIGINAL} </w:instrText>
            </w:r>
            <w:r>
                <w:fldChar w:fldCharType="separate"/>
            </w:r>

            <w:hyperlink w:anchor="OverviewBookmark">
                <w:r>
                    <w:t>Process Overview</w:t>
                </w:r>
            </w:hyperlink>

            <w:r>
                <w:fldChar w:fldCharType="end"/>
            </w:r>
        </w:p>
    """)

    heading._p.addprevious(toc)

    doc.save(source)

    original = source.read_bytes()

    # Default conversion must preserve the original TOC.
    standard_report = convert(
        source,
        reference,
        standard,
        [1],
    )

    assert "toc_fields_reconfigured" not in standard_report

    result = convert(
        source,
        reference,
        output,
        [1],
        update_toc=True,
    )

    assert result["toc_fields_reconfigured"] == 1
    assert result["toc_entries_verified"] == 1
    assert result["toc_refresh_required"] is True

    assert source.read_bytes() == original

    with (
        DocxPackage(standard) as before,
        DocxPackage(output) as after,
    ):
        old = before.xml(DOCUMENT_PART)
        new = after.xml(DOCUMENT_PART)

        assert (
            old.xpath(
                "//w:instrText/text()",
                namespaces=NS,
            )[0].strip()
            == ORIGINAL
        )

        assert (
            new.xpath(
                "//w:instrText/text()",
                namespaces=NS,
            )[0].strip()
            == TARGET
        )

        assert new.xpath(
            "//w:fldChar/@w:dirty",
            namespaces=NS,
        ) == ["true"]

        # Authorize only the expected TOC transformation.
        configure_toc(old)

        assert signature(old) == signature(new)

        assert before.media_hashes() == after.media_hashes()

    assert len(Document(output).tables) == 0


def test_section_formatting_integration(
    reference, tmp_path, monkeypatch
):
    from docx_table_converter import converter
    from docx_table_converter.section_formatting import (
        normalize_sections,
    )

    source = tmp_path / "section_source.docx"
    output = tmp_path / "section_formatted.docx"

    doc = Document()

    add_section_table(doc, overview=False)

    doc.save(source)

    calls = []

    def tracked_normalization(
        root,
        destination_styles,
        reference_styles,
    ):
        calls.append(True)

        assert not root.xpath(
            "//w:tbl",
            namespaces=NS,
        )

        return normalize_sections(
            root,
            destination_styles,
            reference_styles,
        )

    monkeypatch.setattr(
        converter,
        "normalize_sections",
        tracked_normalization,
    )

    result = converter.convert(
        source,
        reference,
        output,
        [1],
        normalize_section_layout=True,
    )

    assert calls == [True]
    assert output.exists()

    assert (
        result["section_headings_normalized"] == 0
    )

    assert len(Document(output).tables) == 0
