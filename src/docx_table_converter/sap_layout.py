"""Read-only recognition of SAP training-document layout candidates."""

import re

from lxml import etree

from .constants import NS, w_tag


def xp(node, expression):
    return etree.XPath(expression, namespaces=NS)(node)


def text(node):
    return " ".join("".join(xp(node, ".//w:t/text()")).split())


def style(paragraph):
    return next(
        iter(xp(paragraph, "./w:pPr/w:pStyle/@w:val")),
        None,
    )


def candidate(kind, strategy, reason):
    return {
        "kind": kind,
        "strategy": strategy,
        "reason": reason,
        "requires_review": True,
    }


def row_shape(row, width):
    """Return physical cell spans and omitted trailing grid count."""

    if xp(row, "./w:trPr/w:gridBefore"):
        return None

    spans = []

    try:
        for cell in row.findall(w_tag("tc")):
            values = xp(cell, "./w:tcPr/w:gridSpan/@w:val")

            if len(values) > 1:
                return None

            spans.append(int(values[0]) if values else 1)

        after = xp(row, "./w:trPr/w:gridAfter/@w:val")

        if len(after) > 1:
            return None

        omitted = int(after[0]) if after else 0

    except ValueError:
        return None

    if not spans or min(spans) < 1 or omitted < 0 or sum(spans) + omitted != width:
        return None

    return tuple(spans), omitted


def cover_matches(cells):
    paragraphs = cells[0].findall(w_tag("p"))

    labels = []
    has_value = False

    for p in paragraphs:
        value = text(p)

        if style(p) == "Heading2Cover":
            if not value or (labels and not has_value):
                return False

            labels.append(value.rstrip(":").casefold())

            has_value = False

        elif style(p) == "Text2Cover":
            if value and not labels:
                return False

            has_value |= bool(value)

        else:
            return False

    allowed = {
        "product",
        "level",
        "focus",
        "author",
        "authors",
        "version",
        "last update",
        "last change",
    }

    if not (
        has_value
        and {"product", "level", "focus"} <= set(labels) <= allowed
        and len(labels) == len(set(labels))
    ):
        return False

    return all(
        any(
            style(p) == "Heading2Cover" and text(p).rstrip(":").casefold() == heading
            for p in cell.findall(w_tag("p"))
        )
        for cell, heading in zip(
            cells[1:],
            ("motivation", "prerequisites"),
        )
    )


def classify_sap_layout(table):
    """Return a candidate or None; never authorize transformation."""

    if xp(
        table,
        ".//w:tbl | .//w:vMerge | .//w:hMerge | " ".//wp:anchor | .//w:object",
    ):
        return None

    rows = table.findall(w_tag("tr"))

    cells = [row.findall(w_tag("tc")) for row in rows]

    # Reject hidden or wrapped blocks.
    for node, allowed in [
        (table, ("tblPr", "tblGrid", "tr")),
        *((row, ("trPr", "tblPrEx", "tc")) for row in rows),
        *((cell, ("tcPr", "p")) for group in cells for cell in group),
    ]:
        if any(child.tag not in {w_tag(name) for name in allowed} for child in node):
            return None

    width = len(xp(table, "./w:tblGrid/w:gridCol"))

    shapes = [row_shape(row, width) for row in rows]

    if any(shape is None for shape in shapes):
        return None

    # Cover-page metadata and introductory sections.
    if width == 3 and shapes == [((1, 1, 1), 0)] and cover_matches(cells[0]):
        return candidate(
            "SAP_COVER_PAGE",
            "sap_cover_list",
            "Cover styles and recognized metadata groups.",
        )

    if width not in (3, 4) or len(rows) < 3:
        return None

    if shapes[0] != ((1, width - 1), 0) or shapes[1] != ((2, 1), width - 3):
        return None

    heading = cells[0][1].findall(w_tag("p"))

    if len(heading) != 1 or style(heading[0]) != "Heading1" or text(cells[0][0]):
        return None

    title = text(heading[0])
    meta = text(cells[1][0])
    time = text(cells[1][1])

    if not re.match(r"^Time\b", time, re.I):
        return None

    # Repeated instructional and supplemental columns.
    if (
        re.match(r"^Step\s+\d+\s*:", title, re.I)
        and re.match(r"^Task\b", meta, re.I)
        and all(shape == ((2, 1), width - 3) for shape in shapes[2:])
    ):
        return candidate(
            "SAP_INSTRUCTIONAL_LAYOUT",
            "sap_instructional_linear",
            "Step heading, task/time metadata and " "repeated main/margin grid.",
        )

    # Process overview and challenge sections.
    if (
        width == 3
        and (
            title.casefold() == "process overview"
            or re.fullmatch(
                r"(?:\w+\s+)*challenge",
                title,
                re.I,
            )
        )
        and re.match(r"^Learning Objective\b", meta, re.I)
        and all(shape == ((3,), 0) for shape in shapes[2:])
    ):
        return candidate(
            "SAP_SECTION_LAYOUT",
            "sap_section_linear",
            "Section heading, objective/time metadata " "and full-width content rows.",
        )

    return None
