import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import NS, w_tag
from docx_table_converter.sap_cover import (
    DROP_PARAGRAPH,
    plan_cover,
)
from docx_table_converter.sap_layout import text


def paragraph(cell, value=None, style="Text2Cover"):
    p = etree.SubElement(cell, w_tag("p"))

    props = etree.SubElement(p, w_tag("pPr"))

    if style is not None:
        etree.SubElement(
            props,
            w_tag("pStyle"),
        ).set(w_tag("val"), style)

    if value is not None:
        parts = (
            value
            if isinstance(value, tuple)
            else (value,)
        )

        for part in parts:
            run = etree.SubElement(
                p,
                w_tag("r"),
            )

            etree.SubElement(
                run,
                w_tag("t"),
            ).text = part

    return p


def cover(
    width=4,
    prerequisite="PREREQUISITES",
    author=("Author", "s"),
):
    table = etree.Element(w_tag("tbl"))

    grid = etree.SubElement(
        table,
        w_tag("tblGrid"),
    )

    for _ in range(width):
        etree.SubElement(
            grid,
            w_tag("gridCol"),
        )

    row = etree.SubElement(
        table,
        w_tag("tr"),
    )

    cells = [
        etree.SubElement(row, w_tag("tc"))
        for _ in range(width)
    ]

    metadata = [
        ("Product", "Example ERP"),
        ("Level", "Beginner"),
        ("Focus", "Example process"),
        (author, "Example author"),
        ("Version", "1.0"),
        ("Last Update", "January 2026"),
    ]

    for label, value in metadata:
        paragraph(
            cells[0],
            label,
            "Heading2Cover",
        )

        paragraph(cells[0], value)

    paragraph(
        cells[1],
        "MOTIVATION",
        "Heading2Cover",
    )

    paragraph(
        cells[1],
        "Example motivation.",
    )

    if width == 4:
        paragraph(cells[2])

    paragraph(
        cells[-1],
        prerequisite,
        "Heading2Cover",
    )

    paragraph(
        cells[-1],
        "Example prerequisite.",
    )

    paragraph(
        cells[-1],
        "NOTES",
        "Heading2Cover",
    )

    paragraph(
        cells[-1],
        "Example notes.",
    )

    return table, cells


@pytest.mark.parametrize(
    "width",
    [3, 4],
)
def test_cover_column_variants(width):
    table, cells = cover(width)

    before = etree.tostring(table)

    assert (
        classify_table(table)["kind"]
        == "SAP_COVER_PAGE"
    )

    plan = plan_cover(table)

    assert etree.tostring(table) == before

    assert [
        p for p, _ in plan
    ] == list(table.iter(w_tag("p")))

    assert [
        text(p)
        for p, level in plan
        if level == 0
    ] == [
        "Product",
        "Level",
        "Focus",
        "Authors",
        "Version",
        "Last Update",
    ]

    assert sum(
        level == 1
        for _, level in plan
    ) == 6

    assert sum(
        level == DROP_PARAGRAPH
        for _, level in plan
    ) == width - 3


@pytest.mark.parametrize(
    "style",
    [None, "Heading2Cover"],
)
def test_metadata_formatting_only_spacers(style):
    table, cells = cover()

    spacer = paragraph(
        cells[0],
        style=style,
    )

    assert (
        classify_table(table)["kind"]
        == "SAP_COVER_PAGE"
    )

    assert (
        spacer,
        DROP_PARAGRAPH,
    ) in plan_cover(table)


@pytest.mark.parametrize(
    "tag",
    [
        "drawing",
        "bookmarkStart",
        "fldSimple",
        "sdt",
        "numPr",
    ],
)
def test_spacer_with_content_is_rejected(tag):
    table, cells = cover()

    p = cells[2].find(w_tag("p"))

    parent = (
        p.find(w_tag("pPr"))
        if tag == "numPr"
        else p
    )

    etree.SubElement(
        parent,
        w_tag(tag),
    )

    assert (
        classify_table(table)["kind"]
        != "SAP_COVER_PAGE"
    )

    with pytest.raises(ValueError):
        plan_cover(table)


def test_spacer_with_text_is_rejected():
    table, cells = cover()

    paragraph(
        cells[2],
        "Meaningful content",
    )

    assert (
        classify_table(table)["kind"]
        != "SAP_COVER_PAGE"
    )

    with pytest.raises(ValueError):
        plan_cover(table)


def test_observed_heading_spelling_and_singular_author():
    table, cells = cover(
        prerequisite="PREREQUISITIES",
        author="Author",
    )

    assert (
        classify_table(table)["kind"]
        == "SAP_COVER_PAGE"
    )

    plan = plan_cover(table)

    assert "Author" in [
        text(p)
        for p, level in plan
        if level == 0
    ]

    assert "PREREQUISITIES" in [
        text(p)
        for p, level in plan
        if level is None
    ]


def test_inline_drawing_is_preserved():
    table, cells = cover()

    p = paragraph(cells[-1])

    run = etree.SubElement(
        p,
        w_tag("r"),
    )

    drawing = etree.SubElement(
        run,
        w_tag("drawing"),
    )

    inline = etree.SubElement(
        drawing,
        f"{{{NS['wp']}}}inline",
    )

    etree.SubElement(
        inline,
        f"{{{NS['wp']}}}docPr",
        id="1",
        name="Example",
        descr="Existing description",
    )

    before = etree.tostring(p)

    assert (
        classify_table(table)["kind"]
        == "SAP_COVER_PAGE"
    )

    assert (p, None) in plan_cover(table)

    assert etree.tostring(p) == before


def test_floating_drawing_remains_unsupported():
    table, cells = cover()

    p = paragraph(
        cells[0],
        style=None,
    )

    run = etree.SubElement(
        p,
        w_tag("r"),
    )

    drawing = etree.SubElement(
        run,
        w_tag("drawing"),
    )

    etree.SubElement(
        drawing,
        f"{{{NS['wp']}}}anchor",
    )

    assert (
        classify_table(table)["kind"]
        == "COMPLEX"
    )


def test_missing_prerequisites_remains_unsupported():
    table, _ = cover(
        prerequisite="BACKGROUND",
    )

    assert (
        classify_table(table)["kind"]
        != "SAP_COVER_PAGE"
    )
