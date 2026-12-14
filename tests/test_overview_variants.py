"""Synthetic regression fixtures for SAP Process Overview variants."""

import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import w_tag
from docx_table_converter.converter import apply_list
from docx_table_converter.sap_section import (
    employee_group,
    normalize_employees,
    plan_section,
    raw_text,
)


def sub(parent, name, value=None):
    node = etree.SubElement(parent, w_tag(name))
    if value is not None:
        node.set(w_tag("val"), str(value))
    return node


def run(paragraph, *tokens):
    r = sub(paragraph, "r")
    for token in tokens:
        if token in ("tab", "br"):
            sub(r, token)
        else:
            sub(r, "t").text = token
    return r


def row(table, spans, after=0):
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


def paragraph(cell, value=None, style=None):
    p = sub(cell, "p")
    props = sub(p, "pPr")
    if style:
        sub(props, "pStyle", style)
    if value is not None:
        run(p, value)
    return p


def overview(width=3, full_row=False):
    table = etree.Element(w_tag("tbl"))
    grid = sub(table, "tblGrid")
    for _ in range(width):
        sub(grid, "gridCol")
    mark, title = row(table, (1, width - 1))
    paragraph(mark)
    paragraph(title, "Process Overview", "Heading1")
    main, time = row(table, (2, width - 2))
    paragraph(main, "Learning Objective Example.")
    paragraph(main, "Scenario Example.")
    first = paragraph(main, "Employees involved")
    run(first, "tab", "Person A (Role A)")
    paragraph(time, "Time 30 min")
    content, = row(table, (width,) if full_row else (3,),
                   0 if full_row else width - 3)
    paragraph(content, "Original narrative.")
    return table, main, first


def apply_plan(table):
    plan = plan_section(table)
    group = employee_group(table)
    body = etree.Element(w_tag("body"))
    body.append(table)
    for p, level in plan:
        assert level is None
        body.append(p)
    body.remove(table)
    before = [n.text for n in body.iter(w_tag("t"))]
    levels = (etree.Element(w_tag("lvl")), etree.Element(w_tag("lvl")))
    imports = []

    def import_bullets(numbering, imported):
        assert len(imported) == 1
        assert imported[0].get(w_tag("ilvl")) == "0"
        imports.append(imported)
        return 7

    count = normalize_employees(group, None, levels, import_bullets, apply_list)
    assert len(imports) == 1
    assert [n.text for n in body.iter(w_tag("t"))] == before
    bullets = [p for p in body if p.find(f"{w_tag('pPr')}/{w_tag('numPr')}") is not None]
    assert count == len(bullets)
    for p in bullets:
        num = p.find(f"{w_tag('pPr')}/{w_tag('numPr')}")
        assert num.find(w_tag("ilvl")).get(w_tag("val")) == "0"
        assert num.find(w_tag("numId")).get(w_tag("val")) == "7"
        assert not list(p.iter(w_tag("tab")))
        assert not list(p.iter(w_tag("br")))
    return body, [raw_text(p) for p in bullets]


@pytest.mark.parametrize("width,full_row", [(3, False), (4, False), (4, True)])
@pytest.mark.parametrize("layout", ["paragraphs", "soft_breaks"])
def test_employee_variants(width, full_row, layout):
    table, main, first = overview(width, full_row)
    # WM IV uses a separate whitespace-only text run after the label.
    gap = run(first, " ")
    first.insert(2, gap)
    if layout == "soft_breaks":
        run(first, "br")
        run(first, "tab", "Person B (Role B)")
    else:
        second = paragraph(main)
        run(second, "tab", "Person B (Role B)")
        run(second, "tab")  # PP's trailing standalone tab.
    # FI's final alignment-only paragraph is retained without numbering.
    blank = paragraph(main)
    run(blank, "tab", "tab")
    before = etree.tostring(table)
    assert classify_table(table)["kind"] == "SAP_SECTION_LAYOUT"
    plan_section(table)
    assert etree.tostring(table) == before
    body, bullets = apply_plan(table)
    assert bullets == ["Person A (Role A)", "Person B (Role B)"]
    assert blank.getparent() is body
    assert blank.find(f"{w_tag('pPr')}/{w_tag('numPr')}") is None
    assert raw_text(first) == "Employees involved "


@pytest.mark.parametrize("mutation", ["internal_tab", "mixed_break", "page_break",
                                       "empty_line", "missing_tab", "field", "bookmark",
                                       "extra_role", "trailing_text"])
def test_unsafe_employee_layout_rejected(mutation):
    table, main, first = overview()
    item = first.findall(w_tag("r"))[-1]
    if mutation == "internal_tab":
        item.insert(1, etree.Element(w_tag("tab")))
        # Place the tab after the existing text, inside the text-bearing run.
        item.append(item[1])
    elif mutation == "mixed_break":
        sub(item, "br")
    elif mutation == "page_break":
        run(first, "br")[0].set(w_tag("type"), "page")
    elif mutation == "empty_line":
        run(first, "br")
        run(first, "br")
    elif mutation == "missing_tab":
        item.remove(item.find(w_tag("tab")))
    elif mutation == "field":
        sub(item, "fldChar")
    elif mutation == "bookmark":
        sub(first, "bookmarkStart")
    elif mutation == "extra_role":
        item.find(w_tag("t")).text += " Person B (Role B)"
    elif mutation == "trailing_text":
        run(first, "tab")
        run(first, "extra")
    before = etree.tostring(table)
    with pytest.raises(ValueError):
        plan_section(table)
    assert etree.tostring(table) == before


@pytest.mark.parametrize("mutation", ["wrapped", "nested", "wrong_row", "challenge", "step"])
def test_wide_variant_scope(mutation):
    table, main, first = overview(4)
    rows = table.findall(w_tag("tr"))
    if mutation == "wrapped":
        sub(rows[-1].find(w_tag("tc")), "sdt")
    elif mutation == "nested":
        sub(rows[-1].find(w_tag("tc")), "tbl")
    elif mutation == "wrong_row":
        table.remove(rows[-1])
        cells = row(table, (2, 2))
        for cell in cells:
            paragraph(cell, "Unexpected.")
    else:
        title = rows[0].findall(w_tag("tc"))[1]
        next(title.iter(w_tag("t"))).text = "WM Challenge" if mutation == "challenge" else "Step 1: Example"
        if mutation == "step":
            next(main.iter(w_tag("t"))).text = "Task Example"
    before = etree.tostring(table)
    assert classify_table(table)["kind"] not in {"SAP_SECTION_LAYOUT", "SAP_INSTRUCTIONAL_LAYOUT"}
    with pytest.raises(ValueError):
        plan_section(table)
    assert etree.tostring(table) == before
