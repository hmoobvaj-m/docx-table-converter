"""Regression fixtures for the final recognized training layouts."""
from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import w_tag
from docx_table_converter.converter import plan_table
from docx_table_converter.navigation import repair_pp_cache
from docx_table_converter.remaining_layouts import (
    DATA_HEADERS, INLINE_FRAME, STORY_HEADINGS, add_record_labels,
    classify_extended, nested_group, text, xp,
)
from docx_table_converter.validator import pageref_targets_valid, native_list_signatures
from test_step22_grid_variants import sub, paragraph, row


def table(parent, width):
    t = sub(parent, "tbl")
    g = sub(t, "tblGrid")
    for _ in range(width):
        sub(g, "gridCol")
    return t


def step(parent, title):
    t = table(parent, 3)
    marker, head = row(t, ((1, 2), 0))
    paragraph(marker)
    h = paragraph(head, title, "Heading1")
    main, margin = row(t, ((2, 1), 0))
    paragraph(main, "Task Original task.")
    paragraph(main, "Description Original description.")
    paragraph(margin, "Time 10 min")
    for c in row(t, ((2, 1), 0)):
        paragraph(c)
    main, margin = row(t, ((2, 1), 0))
    paragraph(main, "Original instruction.")
    paragraph(margin, "Supplemental value", "Margin")
    return t, h, main, margin


def nested_fixture():
    body = etree.Element(w_tag("body"))
    t, h, main, margin = step(body, "Step 2: Change Routing")
    n = table(main, 2)
    for values in [DATA_HEADERS["Step 2: Change Routing"], ("Part A", "10"), ("Part B", "20")]:
        for c, value in zip(row(n, ((1, 1), 0)), values):
            paragraph(c, value)
    paragraph(main, "Closing instruction.")
    return t, n


def test_nested_records_preserve_source_and_repeat_labels():
    t, n = nested_fixture()
    before = etree.tostring(t)
    g = nested_group(t)
    assert g is not None
    assert classify_table(t)["kind"] == "SAP_INSTRUCTIONAL_LAYOUT"
    assert [p for p, _ in plan_table(t)] == list(t.iter(w_tag("p")))
    assert etree.tostring(t) == before
    add_record_labels(g)
    assert [text(p) for record in g.records for p in record] == [
        "Component: Part A", "Operation: 10", "Component: Part B", "Operation: 20"]
    assert [text(p) for p in g.headers] == ["Component", "Operation"]


@pytest.mark.parametrize("mutation", ["header", "merge", "field", "extra_table", "unknown_title"])
def test_unrecognized_nested_data_rejected(mutation):
    t, n = nested_fixture()
    if mutation == "header":
        n.find(".//" + w_tag("t")).text = "Unrecognized column"
    elif mutation == "merge":
        sub(sub(n.find(".//" + w_tag("tc")), "tcPr"), "vMerge")
    elif mutation == "field":
        sub(sub(n.find(".//" + w_tag("p")), "r"), "instrText").text = "PAGE"
    elif mutation == "extra_table":
        n.getparent().append(deepcopy(n))
    else:
        xp(t, "./w:tr[1]/w:tc[2]//w:t")[0].text = "Step 2: Unknown"
    assert nested_group(t) is None
    with pytest.raises(ValueError):
        plan_table(t)


@pytest.mark.parametrize("title", STORY_HEADINGS)
def test_story_named_sections(title):
    body = etree.Element(w_tag("body"))
    t, _, _, _ = step(body, title)
    assert classify_extended(t) == "SAP_INSTRUCTIONAL_LAYOUT"
    assert [p for p, _ in plan_table(t)] == list(t.iter(w_tag("p")))


def test_empty_heading_layout():
    b = etree.Element(w_tag("body"))
    t = table(b, 2)
    m, h = row(t, ((1, 1), 0))
    paragraph(m)
    p = paragraph(h, style="Heading1")
    assert classify_extended(t) == "SAP_EMPTY_HEADING_LAYOUT"
    assert len(plan_table(t)) == 2
    sub(sub(p, "r"), "t").text = "Meaningful content"
    assert classify_extended(t) is None


def native(p):
    props = p.find(w_tag("pPr"))
    if props is None:
        props = etree.Element(w_tag("pPr"))
        p.insert(0, props)
    num = sub(props, "numPr")
    sub(num, "ilvl", 1)
    sub(num, "numId", 7)
    return num


def test_existing_main_list_is_preserved():
    body = etree.Element(w_tag("body"))
    t, _, main, _ = step(body, "Step 1: Example")
    p = main.find(w_tag("p"))
    native(p)
    before = native_list_signatures(body, {"7"})
    plan = plan_table(t)
    assert dict(plan)[p] is None
    for p, _ in plan:
        body.append(p)
    body.remove(t)
    assert native_list_signatures(body, {"7"}) == before
    xp(body, ".//w:ilvl")[0].set(w_tag("val"), "0")
    assert native_list_signatures(body, {"7"}) != before


def test_existing_margin_list_is_not_overwritten():
    body = etree.Element(w_tag("body"))
    t, _, _, margin = step(body, "Step 1: Example")
    native(margin.find(w_tag("p")))
    with pytest.raises(ValueError):
        plan_table(t)


def test_co_challenge_frame():
    body = etree.Element(w_tag("body"))
    t = table(body, 4)
    m, h = row(t, ((1, 3), 0))
    paragraph(m)
    p = paragraph(h, "CO-CCA Challenge", "Heading1")
    frame = sub(p.find(w_tag("pPr")), "framePr")
    frame.attrib.update(INLINE_FRAME)
    a, b = row(t, ((2, 1), 1))
    paragraph(a, "Learning Objective Original objective.")
    paragraph(b, "Time 20 min")
    for shape in [((3,), 1), ((2, 1), 1), ((2, 1), 1)]:
        for c in row(t, shape):
            paragraph(c)
    assert classify_extended(t) == "SAP_SECTION_LAYOUT"
    assert [p for p, _ in plan_table(t)] == list(t.iter(w_tag("p")))
    frame.set(w_tag("hSpace"), "12")
    assert classify_extended(t) is None


def fld(p, kind):
    sub(sub(p, "r"), "fldChar").set(w_tag("fldCharType"), kind)


def instr(p, code):
    sub(sub(p, "r"), "instrText").text = code


def entry(body, anchor, first=False):
    p = paragraph(body, style="TOC1")
    if first:
        fld(p, "begin")
        instr(p, r' TOC \o "1-3" \h \z \u ')
        fld(p, "separate")
    link = sub(p, "hyperlink")
    link.set(w_tag("anchor"), anchor)
    sub(sub(link, "r"), "t").text = "Cached heading"
    sub(sub(link, "r"), "tab")
    fld(link, "begin")
    instr(link, f" PAGEREF {anchor} \\h ")
    fld(link, "separate")
    sub(sub(link, "r"), "t").text = "1"
    fld(link, "end")
    return p


def pp_cache():
    body = etree.Element(w_tag("body"))
    anchors = [f"_Toc{100+i}" for i in range(17)]
    titles = ["Process Overview", *[f"Step {i}: Example" for i in range(1, 16)], "PP Challenge"]
    old = [anchors[0], anchors[1], "_Toc999", anchors[4], anchors[4], *anchors[5:]]
    for i, a in enumerate(old):
        entry(body, a, first=i == 0)
    fld(paragraph(body), "end")
    for i, (a, title) in enumerate(zip(anchors, titles)):
        t, h, _, _ = step(body, title)
        start = sub(h, "bookmarkStart")
        start.set(w_tag("name"), a)
        start.set(w_tag("id"), str(i))
        end = sub(h, "bookmarkEnd")
        end.set(w_tag("id"), str(i))
    t = table(body, 2)
    m, h = row(t, ((1, 1), 0))
    paragraph(m)
    paragraph(h, style="Heading1")
    body.insert(len(body)-2, t)
    return body, anchors


def test_pp_cache_uses_existing_bookmarks():
    body, anchors = pp_cache()
    old = [etree.tostring(t) for t in body.findall(w_tag("tbl"))]
    assert not pageref_targets_valid(body)
    assert repair_pp_cache(body) == 17
    assert xp(body, ".//w:hyperlink/@w:anchor") == anchors
    assert xp(body, ".//w:hyperlink//w:t[text()='?']/text()") == ["?", "?"]
    assert pageref_targets_valid(body)
    assert [etree.tostring(t) for t in body.findall(w_tag("tbl"))] == old
    assert repair_pp_cache(body) == 0


def test_pp_cache_rejects_ambiguous_destinations():
    body, anchors = pp_cache()
    xp(body, ".//w:bookmarkStart")[1].set(w_tag("name"), anchors[0])
    with pytest.raises(ValueError, match="ambiguous destination"):
        repair_pp_cache(body)


def test_pageref_split_and_simple():
    body = etree.Element(w_tag("body"))
    p = paragraph(body)
    sub(p, "bookmarkStart").set(w_tag("name"), "Anchor")
    fld(p, "begin")
    instr(p, " PAGE")
    instr(p, 'REF "Anchor" \\h ')
    fld(p, "separate")
    fld(p, "end")
    simple = sub(p, "fldSimple")
    simple.set(w_tag("instr"), " PAGEREF Anchor ")
    assert pageref_targets_valid(body)
    simple.set(w_tag("instr"), " PAGEREF Missing ")
    assert not pageref_targets_valid(body)
