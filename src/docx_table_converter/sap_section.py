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

    # Validate employee formatting before modifying anything.
    employee_group(table)

    return [
        (paragraph, None)
        for row in table.findall(w_tag("tr"))
        for cell in row.findall(w_tag("tc"))
        for paragraph in cell.findall(w_tag("p"))
    ]


def plain_runs(paragraph):
    """Restrict employee transformations to ordinary text runs."""

    if any(
        child.tag
        not in {
            w_tag("pPr"),
            w_tag("r"),
        }
        for child in paragraph
    ):
        raise ValueError("Unsupported employee paragraph markup.")

    runs = paragraph.findall(w_tag("r"))

    for run in runs:
        if any(
            child.tag
            not in {
                w_tag("rPr"),
                w_tag("t"),
                w_tag("tab"),
            }
            for child in run
        ):
            raise ValueError("Unsupported employee run markup.")

        props = run.find(w_tag("rPr"))

        if props is not None and props.find(w_tag("rPrChange")) is not None:
            raise ValueError("Employee run contains revisions.")

    return runs


def value_parts(runs):
    """Identify employee text and its leading layout tabs."""

    seen_text = False
    tabs = []
    parts = []

    for run in runs:
        for child in run:
            if child.tag == w_tag("tab"):
                if seen_text:
                    raise ValueError("Unexpected internal employee tab.")

                tabs.append(child)

            elif child.tag == w_tag("t"):
                seen_text = True
                parts.append(child.text or "")

    value = "".join(parts)

    if not tabs or not re.fullmatch(
        r"[^()]+\([^()]+\)\s*",
        value,
    ):
        raise ValueError("Unrecognized employee name/role layout.")

    return value, tabs


def employee_group(table):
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

    group = paragraphs[matches[0] :]

    # Exclude trailing layout paragraphs from the employee group.
    # They remain in the document.
    while len(group) > 1 and all(child.tag == w_tag("pPr") for child in group[-1]):
        group.pop()

    first = plain_runs(group[0])

    if (
        len(first) < 2
        or text(first[0]).rstrip(":").casefold() != "employees involved"
        or first[0].find(w_tag("tab")) is not None
    ):
        raise ValueError("Employee label must occupy its own run.")

    value_parts(first[1:])

    for paragraph in group[1:]:
        value_parts(plain_runs(paragraph))

    return tuple(group)


def raw_text(node):
    return "".join(child.text or "" for child in node.iter(w_tag("t")))


def normalize_employees(
    group,
    numbering,
    levels,
    import_list,
    apply_list,
):
    """Replace manual employee alignment with a native bullet list."""

    if not group:
        return 0

    first, *rest = group

    parent = first.getparent()

    if any(paragraph.getparent() is not parent for paragraph in group):
        raise ValueError("Employee paragraphs have different parents.")

    start = parent.index(first)

    if list(parent)[start : start + len(group)] != list(group):
        raise ValueError("Employee paragraphs are not contiguous.")

    runs = plain_runs(first)

    values = [
        value_parts(runs[1:]),
        *(value_parts(plain_runs(paragraph)) for paragraph in rest),
    ]

    label = raw_text(runs[0])

    before_text = [value for value, _ in values]

    # Separate the first employee from its existing category label.
    bullet = etree.Element(w_tag("p"))

    props = first.find(w_tag("pPr"))

    if props is not None:
        bullet.append(deepcopy(props))

    for run in runs[1:]:
        bullet.append(run)

    parent.insert(start + 1, bullet)

    items = [bullet, *rest]

    bullet_levels = standalone_bullet_levels(levels)

    num_id = import_list(
        numbering,
        bullet_levels,
    )

    for paragraph, (_, tabs) in zip(items, values):
        # Remove only previously validated leading layout tabs.
        for tab in tabs:
            tab.getparent().remove(tab)

        apply_list(
            paragraph,
            num_id,
            0,
            bullet_levels,
        )

    if [raw_text(p) for p in items] != before_text or raw_text(first) != label:
        raise ValueError("Employee list text changed.")

    return len(items)
