import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.sap_layout import classify_sap_layout


def paragraph(cell, value, style=None):
    p = etree.SubElement(cell, w_tag("p"))

    if style:
        props = etree.SubElement(p, w_tag("pPr"))

        etree.SubElement(props, w_tag("pStyle")).set(w_tag("val"), style)

    run = etree.SubElement(p, w_tag("r"))

    etree.SubElement(run, w_tag("t")).text = value

    return p


def table(width, shapes):
    root = etree.Element(
        w_tag("tbl"),
        nsmap={"w": NS["w"]},
    )

    grid = etree.SubElement(root, w_tag("tblGrid"))

    for _ in range(width):
        etree.SubElement(grid, w_tag("gridCol"))

    for spans, omitted in shapes:
        row = etree.SubElement(root, w_tag("tr"))

        if omitted:
            props = etree.SubElement(row, w_tag("trPr"))

            etree.SubElement(props, w_tag("gridAfter")).set(w_tag("val"), str(omitted))

        for span in spans:
            cell = etree.SubElement(row, w_tag("tc"))

            if span != 1:
                props = etree.SubElement(cell, w_tag("tcPr"))

                etree.SubElement(props, w_tag("gridSpan")).set(w_tag("val"), str(span))

    return root


def cover():
    root = table(3, [((1, 1, 1), 0)])

    a, b, c = root.findall(f"{w_tag('tr')}/{w_tag('tc')}")

    for label in (
        "Product",
        "Level",
        "Focus",
        "Authors",
        "Version",
        "Last Update",
    ):
        paragraph(a, label, "Heading2Cover")
        paragraph(a, "Value", "Text2Cover")
        paragraph(a, "", "Text2Cover")

    paragraph(b, "MOTIVATION", "Heading2Cover")
    paragraph(b, "Text", "Text2Cover")

    paragraph(c, "PREREQUISITES", "Heading2Cover")
    paragraph(c, "Text", "Text2Cover")

    return root


def section(title, width=3, step=False):
    shapes = [
        ((1, width - 1), 0),
        ((2, 1), width - 3),
    ]

    shapes += [((2, 1), width - 3)] * 2 if step else [((3,), 0)] * 2

    root = table(width, shapes)

    rows = [row.findall(w_tag("tc")) for row in root.findall(w_tag("tr"))]

    p = paragraph(rows[0][0], "")

    etree.SubElement(
        p.find(w_tag("r")),
        w_tag("drawing"),
    )

    paragraph(rows[0][1], title, "Heading1")

    paragraph(
        rows[1][0],
        "Task Create customer" if step else "Learning Objective Understand process",
    )

    paragraph(rows[1][1], "Time 10 min")

    for row in rows[2:]:
        for cell in row:
            paragraph(cell, "Example")

    return root


def test_cover():
    root = cover()

    before = etree.tostring(root)

    result = classify_sap_layout(root)

    assert result["kind"] == "SAP_COVER_PAGE"
    assert result["requires_review"] is True
    assert etree.tostring(root) == before


@pytest.mark.parametrize("width", [3, 4])
def test_instructional(width):
    root = section(
        "Step 6: Create Sales Order",
        width,
        step=True,
    )

    assert classify_sap_layout(root)["kind"] == "SAP_INSTRUCTIONAL_LAYOUT"


@pytest.mark.parametrize(
    "title",
    ["Process Overview", "SD Challenge"],
)
def test_section(title):
    assert classify_sap_layout(section(title))["kind"] == "SAP_SECTION_LAYOUT"


@pytest.mark.parametrize(
    "marker",
    ["vMerge", "hMerge"],
)
def test_reject_merge(marker):
    root = section(
        "Step 1: Create Customer",
        step=True,
    )

    props = root.find(f".//{w_tag('tcPr')}")

    etree.SubElement(props, w_tag(marker))

    assert classify_sap_layout(root) is None


def test_reject_bad_grid():
    root = section(
        "Step 6: Create Sales Order",
        4,
        step=True,
    )

    after = root.find(f".//{w_tag('gridAfter')}")

    after.set(w_tag("val"), "0")

    assert classify_sap_layout(root) is None


def test_reject_unrelated_heading():
    assert classify_sap_layout(section("Other", step=True)) is None


def test_reject_missing_cover_category_value():
    root = cover()

    cell = root.find(f".//{w_tag('tc')}")

    cell.remove(cell.findall(w_tag("p"))[1])

    assert classify_sap_layout(root) is None


@pytest.mark.parametrize(
    "factory, expected",
    [
        (cover, "SAP_COVER_PAGE"),
        (
            lambda: section(
                "Step 1: Create Customer",
                step=True,
            ),
            "SAP_INSTRUCTIONAL_LAYOUT",
        ),
        (
            lambda: section(
                "Step 6: Create Sales Order",
                width=4,
                step=True,
            ),
            "SAP_INSTRUCTIONAL_LAYOUT",
        ),
        (
            lambda: section("Process Overview"),
            "SAP_SECTION_LAYOUT",
        ),
    ],
)
def test_python_docx_compatibility(factory, expected):
    from docx.oxml import parse_xml

    root = parse_xml(etree.tostring(factory()))

    before = etree.tostring(root)

    assert classify_sap_layout(root)["kind"] == expected
    assert etree.tostring(root) == before
