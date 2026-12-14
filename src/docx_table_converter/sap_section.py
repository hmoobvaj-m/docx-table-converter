"""Linearize SAP overview and challenge sections."""

import re
from copy import deepcopy

from lxml import etree

from .constants import w_tag
from .sap_layout import classify_sap_layout, text
from .sap_instructional import (
    validate_compatibility,
    standalone_bullet_levels,
)


def plan_section(table):
    """Preserve section paragraphs in their original reading order."""

    candidate = classify_sap_layout(table)

    if candidate is None or candidate["kind"] != "SAP_SECTION_LAYOUT":
        raise ValueError("Expected a recognized SAP section layout.")

    validate_compatibility(table)
    employee_group(table)

    return [
        (paragraph, None)
        for row in table.findall(w_tag("tr"))
        for cell in row.findall(w_tag("tc"))
        for paragraph in cell.findall(w_tag("p"))
    ]


def raw_text(node):
    return "".join(child.text or "" for child in node.iter(w_tag("t")))


def plain_runs(paragraph):
    """Restrict employee transformations to ordinary text and layout runs."""

    if any(child.tag not in {w_tag("pPr"), w_tag("r")} for child in paragraph):
        raise ValueError("Unsupported employee paragraph markup.")

    runs = paragraph.findall(w_tag("r"))

    for run in runs:
        if any(
            child.tag not in {w_tag(name) for name in ("rPr", "t", "tab", "br")}
            for child in run
        ):
            raise ValueError("Unsupported employee run markup.")

        if run.find(f".//{w_tag('rPrChange')}") is not None:
            raise ValueError("Employee run contains revisions.")

        for child in run:
            if child.tag in {w_tag("tab"), w_tag("br")} and (
                child.attrib or len(child) or (child.text or "").strip()
            ):
                raise ValueError("Unsupported employee layout control.")

    return runs


def layout_only(run, kind):
    children = [child for child in run if child.tag != w_tag("rPr")]
    return bool(children) and all(child.tag == w_tag(kind) for child in children)


def value_parts(runs):
    """Identify one name/role and its leading or trailing alignment tabs."""

    seen_text = False
    trailing = False
    leading_tabs = []
    trailing_tabs = []
    parts = []

    for run in runs:
        for child in run:
            if child.tag == w_tag("tab"):
                if seen_text:
                    if not layout_only(run, "tab"):
                        raise ValueError("Unexpected internal employee tab.")
                    trailing = True
                    trailing_tabs.append(child)
                else:
                    leading_tabs.append(child)

            elif child.tag == w_tag("t"):
                if trailing:
                    raise ValueError("Unexpected internal employee tab.")
                seen_text = True
                parts.append(child.text or "")

            elif child.tag != w_tag("rPr"):
                raise ValueError("Unsupported employee value markup.")

    value = "".join(parts)

    if not leading_tabs or not re.fullmatch(r"[^()]+\([^()]+\)\s*", value):
        raise ValueError("Unrecognized employee name/role layout.")

    return value, leading_tabs + trailing_tabs


def employee_parts(group, *, tab_separated=False):
    """Plan paragraph and standalone line-break-separated employee entries."""

    first = plain_runs(group[0])

    if (
        len(first) < 2
        or text(first[0]).rstrip(":").casefold() != "employees involved"
        or any(child.tag not in {w_tag("rPr"), w_tag("t")} for child in first[0])
    ):
        raise ValueError("Employee label must occupy its own run.")

    # Preserve a separate whitespace-only text run with the label (WM IV).
    offset = 1
    while offset < len(first):
        run = first[offset]
        if (
            not run.findall(w_tag("t"))
            or raw_text(run).strip()
            or any(child.tag not in {w_tag("rPr"), w_tag("t")} for child in run)
        ):
            break
        offset += 1

    items = []
    separators = []

    for index, paragraph in enumerate(group):
        runs = first[offset:] if index == 0 else plain_runs(paragraph)
        line = []

        for run_index, run in enumerate(runs):
            # MM uses four tabs (three tab-only runs, followed by a tab
            # and text in one run) between two complete name/role values.
            if (
                tab_separated and line and raw_text(run) == ""
                and layout_only(run, "tab")
                and re.fullmatch(r"[^()]+\([^()]+\)\s*", "".join(raw_text(r) for r in line))
                and run_index + 3 < len(runs)
                and all(layout_only(r, "tab") and len(r.findall(w_tag("tab"))) == 1
                        for r in runs[run_index:run_index + 3])
                and [c.tag for c in runs[run_index + 3] if c.tag != w_tag("rPr")]
                == [w_tag("tab"), w_tag("t")]
            ):
                value, tabs = value_parts(line)
                items.append((paragraph, tuple(line), value, tabs))
                line = []
            if layout_only(run, "br") and len(run.findall(w_tag("br"))) == 1:
                value, tabs = value_parts(line)
                items.append((paragraph, tuple(line), value, tabs))
                separators.append(run)
                line = []
            else:
                line.append(run)

        value, tabs = value_parts(line)
        items.append((paragraph, tuple(line), value, tabs))

    return items, separators


def employee_group(table, *, tab_separated=False):
    """Find and validate the Process Overview employee group."""

    rows = table.findall(w_tag("tr"))
    heading = rows[0].findall(w_tag("tc"))[1]

    if text(heading).casefold() != "process overview":
        return ()

    paragraphs = rows[1].findall(w_tag("tc"))[0].findall(w_tag("p"))
    matches = [
        index
        for index, paragraph in enumerate(paragraphs)
        if text(paragraph).casefold().startswith("employees involved")
    ]

    if not matches:
        return ()

    if len(matches) != 1:
        raise ValueError("Ambiguous employee list.")

    group = paragraphs[matches[0]:]

    # Retain trailing formatting-only and alignment-tab-only paragraphs.
    # They must not become empty bullet items.
    while len(group) > 1:
        paragraph = group[-1]
        if all(child.tag == w_tag("pPr") for child in paragraph):
            group.pop()
            continue

        runs = plain_runs(paragraph)
        if runs and all(layout_only(run, "tab") for run in runs):
            group.pop()
            continue
        break

    employee_parts(group, tab_separated=tab_separated)
    return tuple(group)


def normalize_employees(group, numbering, levels, import_list, apply_list, *, tab_separated=False):
    """Replace validated employee alignment with native bullet items."""

    if not group:
        return 0

    first = group[0]
    parent = first.getparent()

    if any(paragraph.getparent() is not parent for paragraph in group):
        raise ValueError("Employee paragraphs have different parents.")

    start = parent.index(first)
    if list(parent)[start:start + len(group)] != list(group):
        raise ValueError("Employee paragraphs are not contiguous.")

    items, separators = employee_parts(group, tab_separated=tab_separated)
    before_text = [node.text for p in group for node in p.iter(w_tag("t"))]
    bullet_levels = standalone_bullet_levels(levels)
    num_id = import_list(numbering, bullet_levels)

    for run in separators:
        run.getparent().remove(run)

    original_props = {p: deepcopy(p.find(w_tag("pPr"))) for p in group}
    used_sources = {first}
    cursor = first
    output = []

    for source, runs, _, tabs in items:
        if source in used_sources:
            paragraph = etree.Element(w_tag("p"))
            props = original_props[source]
            if props is not None:
                paragraph.append(deepcopy(props))
            parent.insert(parent.index(cursor) + 1, paragraph)
            for run in runs:
                paragraph.append(run)
        else:
            paragraph = source
            if paragraph.getprevious() is not cursor:
                raise ValueError("Employee item order changed unexpectedly.")

        for tab in tabs:
            tab.getparent().remove(tab)

        apply_list(paragraph, num_id, 0, bullet_levels)
        output.append(paragraph)
        used_sources.add(source)
        cursor = paragraph

    if (
        [raw_text(p) for p in output] != [item[2] for item in items]
        or [node.text for p in [first, *output] for node in p.iter(w_tag("t"))]
        != before_text
    ):
        raise ValueError("Employee list text changed.")

    return len(output)
