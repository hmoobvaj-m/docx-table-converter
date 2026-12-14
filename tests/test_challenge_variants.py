"""Synthetic Challenge layout tests; no proprietary document fixtures."""

import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import NS, w_tag
from docx_table_converter.sap_section import employee_group, plan_section
from test_overview_variants import paragraph, row, run, sub


PATTERNS = [((3,), (2, 1), (3,)),
            ((3,), (2, 1), (2, 1)),
            ((2, 1), (3,), (2, 1))]


def challenge(pattern, width=3):
    table = etree.Element(w_tag("tbl"))
    grid = sub(table, "tblGrid")
    for _ in range(width):
        sub(grid, "gridCol")
    marker, heading = row(table, (1, width - 1))
    paragraph(marker)
    title = paragraph(heading, "Example Challenge", "Heading1")
    sub(title, "bookmarkStart").set(w_tag("id"), "1")
    sub(title, "bookmarkEnd").set(w_tag("id"), "1")
    main, time = row(table, (2, 1), width - 3)
    paragraph(main, "Learning Objective: Example.")
    paragraph(time, "Time 30 min")
    groups = []
    for spans in pattern:
        cells = row(table, spans, width - 3)
        groups.append(cells)
        for cell in cells:
            paragraph(cell)
    run(groups[0][0].find(w_tag("p")), "Scenario: Original instructions.")
    paragraph(groups[0][0], "Task Information: Original values.")
    # Preserve the closing graphic and its nonvisual metadata verbatim.
    drawing = sub(sub(groups[2][0].find(w_tag("p")), "r"), "drawing")
    inline = etree.SubElement(drawing, f"{{{NS['wp']}}}inline")
    props = etree.SubElement(inline, f"{{{NS['wp']}}}docPr")
    props.set("id", "8")
    props.set("name", "Example closing graphic")
    props.set("descr", "Original description")
    return table, groups


@pytest.mark.parametrize("pattern", [((3,), (3,), (3,)), *PATTERNS])
def test_challenge_variants(pattern):
    table, _ = challenge(pattern)
    before = etree.tostring(table)
    paragraphs = list(table.iter(w_tag("p")))
    payloads = [etree.tostring(p) for p in paragraphs]
    assert classify_table(table)["kind"] == "SAP_SECTION_LAYOUT"
    plan = plan_section(table)
    assert plan == [(p, None) for p in paragraphs]
    assert not employee_group(table)
    assert etree.tostring(table) == before
    # The existing converter moves these same nodes, without rebuilding them.
    body = etree.Element(w_tag("body"))
    body.append(table)
    for p, level in plan:
        assert level is None
        body.insert(body.index(table), p)
    body.remove(table)
    assert list(body) == paragraphs
    assert [etree.tostring(p) for p in body] == payloads


@pytest.mark.parametrize("mutation", [
    "content_margin", "spacer_text", "spacer_field", "closing_text",
    "closing_margin", "wrong_title", "wrong_objective", "wrong_time",
    "wrong_pattern", "wide_grid", "nested", "wrapped", "floating", "merged",
])
def test_unsupported_challenge_rejected(mutation):
    table, groups = challenge(PATTERNS[2], 4 if mutation == "wide_grid" else 3)
    rows = table.findall(w_tag("tr"))
    if mutation == "content_margin":
        run(groups[0][1].find(w_tag("p")), "Unexpected supplemental values.")
    elif mutation == "spacer_text":
        run(groups[1][0].find(w_tag("p")), "Unexpected narrative.")
    elif mutation == "spacer_field":
        sub(sub(groups[1][0].find(w_tag("p")), "r"), "fldChar")
    elif mutation == "closing_text":
        run(groups[2][0].find(w_tag("p")), "Unexpected narrative.")
    elif mutation == "closing_margin":
        run(groups[2][1].find(w_tag("p")), "Unexpected supplemental values.")
    elif mutation == "wrong_title":
        next(rows[0].iter(w_tag("t"))).text = "Process Overview"
    elif mutation == "wrong_objective":
        next(rows[1].iter(w_tag("t"))).text = "Unexpected objective."
    elif mutation == "wrong_time":
        next(rows[1].findall(w_tag("tc"))[1].iter(w_tag("t"))).text = "Unexpected time."
    elif mutation == "wrong_pattern":
        extra, = row(table, (3,))
        paragraph(extra)
    elif mutation == "nested":
        sub(groups[0][0], "tbl")
    elif mutation == "wrapped":
        sub(groups[0][0], "sdt")
    elif mutation == "floating":
        inline = next(table.iter(f"{{{NS['wp']}}}inline"))
        inline.tag = f"{{{NS['wp']}}}anchor"
    elif mutation == "merged":
        sub(groups[0][0].find(w_tag("tcPr")), "vMerge")
    before = etree.tostring(table)
    assert classify_table(table)["kind"] == "COMPLEX"
    with pytest.raises(ValueError):
        plan_section(table)
    assert etree.tostring(table) == before
