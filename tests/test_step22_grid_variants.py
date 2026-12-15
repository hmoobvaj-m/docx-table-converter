"""Recognize observed SAP instructional grids without flattening unknown tables."""

from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import NS, w_tag
from docx_table_converter.sap_instructional import plan_instructional
from docx_table_converter.sap_cover import DROP_PARAGRAPH


def sub(parent, name, value=None):
    node = etree.SubElement(parent, w_tag(name))
    if value is not None:
        node.set(w_tag("val"), str(value))
    return node


def paragraph(cell, value=None, style=None):
    p = sub(cell, "p")
    if style is not None:
        sub(sub(p, "pPr"), "pStyle", style)
    if value is not None:
        sub(sub(p, "r"), "t").text = value
    return p


def row(table, shape):
    spans, after = shape
    tr = sub(table, "tr")
    if after:
        sub(sub(tr, "trPr"), "gridAfter", after)
    cells = []
    for span in spans:
        cell = sub(tr, "tc")
        if span != 1:
            sub(sub(cell, "tcPr"), "gridSpan", span)
        cells.append(cell)
    return cells


# Each variant describes physical spans plus omitted trailing grid columns.
VARIANTS = {
    "mm": (4, ((1, 3), 0), ((2, 2), 0), ((2, 2), 0), ((2, 1), 1), ((2, 1), 1)),
    "pp": (5, ((1, 4), 0), ((3, 2), 0), ((3, 2), 0), ((3, 2), 0), ((2, 2), 1)),
    "wm_i": (6, ((1, 3), 2), ((3, 1), 2), ((2, 3), 1), ((3, 3), 0), ((3, 3), 0)),
    "wm_iv": (4, ((1, 2), 1), ((2, 2), 0), ((2, 2), 0), ((2, 2), 0), ((2, 2), 0)),
    "eam": (3, ((1, 2), 0), ((2, 1), 0), ((3,), 0), ((2, 1), 0), ((2, 1), 0)),
}


def fixture(name, plural=False):
    width, head, meta, space, content, ending = VARIANTS[name]
    table = etree.Element(w_tag("tbl"))
    grid = sub(table, "tblGrid")
    for _ in range(width):
        sub(grid, "gridCol")
    marker, title = row(table, head)
    paragraph(marker)
    paragraph(title, "Step 1: Example", "Heading1")
    task, time = row(table, meta)
    paragraph(task, ("Tasks" if plural else "Task") + " Original task.")
    paragraph(task, "Description Original description.")
    paragraph(time, "Time 10 min")
    for cell in row(table, space):
        paragraph(cell)
    main, margin = row(table, content)
    paragraph(main, "Original instruction.")
    value = paragraph(margin, "Original value", "Margin")
    # The margin planner may drop formatting-only empties, not objects.
    blank = paragraph(margin, style="Margin")
    graphic = paragraph(main)
    drawing = sub(sub(graphic, "r"), "drawing")
    inline = etree.SubElement(drawing, f"{{{NS['wp']}}}inline")
    etree.SubElement(inline, f"{{{NS['wp']}}}docPr", id="7", name="Original diagram", descr="Original description")
    main, margin = row(table, ending)
    paragraph(main, "Original closing instruction.")
    paragraph(margin, "Original closing value", "Margin")
    return table, value, blank, graphic


@pytest.mark.parametrize("name,plural", [(name, False) for name in VARIANTS] + [("eam", True)])
def test_observed_step_grids(name, plural):
    table, value, blank, graphic = fixture(name, plural)
    before = etree.tostring(table)
    paragraphs = list(table.iter(w_tag("p")))
    assert classify_table(table)["kind"] == "SAP_INSTRUCTIONAL_LAYOUT"
    plan = plan_instructional(table)
    assert [p for p, _ in plan] == paragraphs
    assert dict(plan)[value] == 0
    assert dict(plan)[blank] == DROP_PARAGRAPH
    assert dict(plan)[graphic] is None
    if name == "eam":
        spacer = table.findall(w_tag("tr"))[2].find(f"{w_tag('tc')}/{w_tag('p')}")
        assert dict(plan)[spacer] is None
    assert etree.tostring(table) == before
    body = etree.Element(w_tag("body"))
    body.append(table)
    expected = [etree.tostring(p) for p, level in plan if level != DROP_PARAGRAPH]
    for p, level in plan:
        if level != DROP_PARAGRAPH:
            body.insert(body.index(table), p)
    body.remove(table)
    assert [etree.tostring(p) for p in body] == expected


@pytest.mark.parametrize("mutation", [
    "spacer_text", "spacer_picture", "wrong_title", "wrong_time", "wrong_task",
    "extra_cell", "nested", "wrapped", "floating", "vertical_merge",
    "invalid_grid", "later_merged_row",
])
def test_unknown_eam_layouts_rejected(mutation):
    table, value, _, graphic = fixture("eam")
    rows = table.findall(w_tag("tr"))
    spacer = rows[2].find(f"{w_tag('tc')}/{w_tag('p')}")
    if mutation == "spacer_text":
        sub(sub(spacer, "r"), "t").text = "Meaningful content"
    elif mutation == "spacer_picture":
        spacer.append(deepcopy(graphic[-1]))
    elif mutation == "wrong_title":
        next(rows[0].iter(w_tag("t"))).text = "Unexpected heading"
    elif mutation == "wrong_time":
        next(rows[1].findall(w_tag("tc"))[1].iter(w_tag("t"))).text = "Unknown time"
    elif mutation == "wrong_task":
        next(rows[1].iter(w_tag("t"))).text = "Unrecognized metadata"
    elif mutation == "extra_cell":
        paragraph(sub(rows[3], "tc"), "Unexpected data")
    elif mutation == "nested":
        sub(value.getparent(), "tbl")
    elif mutation == "wrapped":
        sub(value.getparent(), "sdt")
    elif mutation == "floating":
        next(graphic.iter(f"{{{NS['wp']}}}inline")).tag = f"{{{NS['wp']}}}anchor"
    elif mutation == "vertical_merge":
        sub(rows[3].find(f"{w_tag('tc')}/{w_tag('tcPr')}"), "vMerge")
    elif mutation == "invalid_grid":
        rows[2].find(f"{w_tag('tc')}/{w_tag('tcPr')}/{w_tag('gridSpan')}").set(w_tag("val"), "4")
    elif mutation == "later_merged_row":
        rows[3].remove(rows[3].findall(w_tag("tc"))[1])
        rows[3].find(f"{w_tag('tc')}/{w_tag('tcPr')}/{w_tag('gridSpan')}").set(w_tag("val"), "3")
    before = etree.tostring(table)
    assert classify_table(table)["kind"] != "SAP_INSTRUCTIONAL_LAYOUT"
    with pytest.raises(ValueError):
        plan_instructional(table)
    assert etree.tostring(table) == before


@pytest.mark.parametrize("name", ["mm", "pp", "wm_i"])
def test_unverified_spacer_content_rejected(name):
    table, *_ = fixture(name)
    spacer = table.findall(w_tag("tr"))[2].find(f"{w_tag('tc')}/{w_tag('p')}")
    sub(sub(spacer, "r"), "t").text = "Meaningful content"
    assert classify_table(table)["kind"] != "SAP_INSTRUCTIONAL_LAYOUT"
