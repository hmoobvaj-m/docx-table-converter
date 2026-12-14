"""Read-only recognition of SAP training-document layout candidates."""

import re

from lxml import etree

from .constants import NS, w_tag
from .cover_picture import plan_cover_picture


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


def is_plain_cover_spacer(paragraph):
    """Recognize a formatting-only paragraph, not just empty text."""

    if paragraph.tag != w_tag("p"):
        return False

    if style(paragraph) not in (
        None,
        "Text2Cover",
        "Heading2Cover",
    ):
        return False

    if [child.tag for child in paragraph] != [w_tag("pPr")]:
        return False

    props = paragraph[0]

    allowed = {
        w_tag("pStyle"),
        w_tag("rPr"),
    }

    if (
        any(child.tag not in allowed for child in props)
        or any(len(props.findall(tag)) > 1 for tag in allowed)
        or any(len(child) for child in props.findall(w_tag("pStyle")))
        or any((node.text or "").strip() for node in paragraph.iter())
    ):
        return False

    run_formatting = {
        w_tag(name)
        for name in (
            "rFonts",
            "b",
            "bCs",
            "sz",
            "szCs",
            "lang",
        )
    }

    return all(
        child.tag in run_formatting and len(child) == 0
        for run_props in props.findall(w_tag("rPr"))
        for child in run_props
    )


def cover_content_cells(cells):
    """Resolve the three content columns of a supported cover layout."""

    if len(cells) == 3:
        return cells

    if len(cells) != 4:
        return None

    spacer = cells[2]

    paragraphs = spacer.findall(w_tag("p"))
    properties = spacer.find(w_tag("tcPr"))

    if (
        not paragraphs
        or any(
            child.tag not in {
                w_tag("tcPr"),
                w_tag("p"),
            }
            for child in spacer
        )
        or (
            properties is not None
            and any(
                child.tag != w_tag("tcW") or len(child)
                for child in properties
            )
        )
        or not all(
            is_plain_cover_spacer(p)
            for p in paragraphs
        )
    ):
        return None

    return [
        cells[0],
        cells[1],
        cells[3],
    ]


def cover_heading_key(value):
    """Recognize observed heading spellings without rewriting text."""

    key = value.strip().rstrip(":").strip().casefold()

    return (
        "prerequisites"
        if key == "prerequisities"
        else key
    )


def cover_matches(cells, picture=None):
    cells = cover_content_cells(cells)

    if cells is None:
        return False

    paragraphs = cells[0].findall(w_tag("p"))

    labels = []
    has_value = False

    for p in paragraphs:
        value = text(p)

        if picture is not None and p is picture.date:
            if not labels or labels[-1] != "last update":
                return False

            has_value = True
            continue

        if picture is not None and p is picture.paragraph:
            if not has_value:
                return False

            continue

        if is_plain_cover_spacer(p):
            continue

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
            style(p) == "Heading2Cover" and cover_heading_key(text(p)) == heading
            for p in cell.findall(w_tag("p"))
        )
        for cell, heading in zip(
            cells[1:],
            ("motivation", "prerequisites"),
        )
    )


def challenge_split_rows(cells, shapes):
    """Recognize the observed three-row Challenge content/closing variants."""

    full = ((3,), 0)
    split = ((2, 1), 0)

    if tuple(shapes[2:]) not in {
        (full, split, full),
        (full, split, split),
        (split, full, split),
    }:
        return False

    def blank(cell):
        paragraphs = cell.findall(w_tag("p"))
        return (
            len(paragraphs) == 1
            and all(child.tag == w_tag("pPr") for child in paragraphs[0])
            and not text(cell)
        )

    # The extra cells in these variants are layout-only. They are retained
    # by the existing section planner, not discarded or converted to bullets.
    return (
        bool(text(cells[2][0]))
        and all(blank(cell) for cell in cells[2][1:])
        and all(blank(cell) for cell in cells[3])
        and not text(cells[4][0])
        and all(blank(cell) for cell in cells[4][1:])
    )


def classify_sap_layout(table):
    """Return a candidate or None; never authorize transformation."""

    if xp(
        table,
        ".//w:tbl | .//w:vMerge | .//w:hMerge | .//w:object",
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

    picture = plan_cover_picture(table)

    if xp(table, ".//wp:anchor") and picture is None:
        return None

    # Cover-page metadata and introductory sections.
    if (
        width in (3, 4)
        and shapes == [((1,) * width, 0)]
        and cover_matches(cells[0], picture)
    ):
        return candidate(
            "SAP_COVER_PAGE",
            "sap_cover_list",
            "Cover styles and recognized metadata groups.",
        )

    if xp(table, ".//wp:anchor"):
        return None

    if width not in (3, 4) or len(rows) < 3:
        return None

    if shapes[0] != ((1, width - 1), 0):
        return None

    standard_metadata = shapes[1] == ((2, 1), width - 3)
    wide_metadata = width == 4 and shapes[1] == ((2, 2), 0)

    if not (standard_metadata or wide_metadata):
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
        standard_metadata
        and re.match(r"^Step\s+\d+\s*:", title, re.I)
        and re.match(r"^Task\b", meta, re.I)
        and all(shape == ((2, 1), width - 3) for shape in shapes[2:])
    ):
        return candidate(
            "SAP_INSTRUCTIONAL_LAYOUT",
            "sap_instructional_linear",
            "Step heading, task/time metadata and " "repeated main/margin grid.",
        )

    # Verified Challenge layouts with split content/spacer/closing rows.
    if (
        width == 3
        and standard_metadata
        and re.fullmatch(r"(?:\w+\s+)*challenge", title, re.I)
        and re.match(r"^Learning Objective\b", meta, re.I)
        and challenge_split_rows(cells, shapes)
    ):
        return candidate(
            "SAP_SECTION_LAYOUT",
            "sap_section_linear",
            "Challenge heading, objective/time metadata and verified split rows.",
        )

    # Process overview and challenge sections.
    if (
        re.match(r"^Learning Objective\b", meta, re.I)
        and (
            (
                width == 3
                and standard_metadata
                and (
                    title.casefold() == "process overview"
                    or re.fullmatch(r"(?:\w+\s+)*challenge", title, re.I)
                )
                and all(shape == ((3,), 0) for shape in shapes[2:])
            )
            or (
                wide_metadata
                and title.casefold() == "process overview"
                and all(
                    shape in {((3,), 1), ((4,), 0)}
                    for shape in shapes[2:]
                )
            )
        )
    ):
        return candidate(
            "SAP_SECTION_LAYOUT",
            "sap_section_linear",
            "Section heading, objective/time metadata " "and full-width content rows.",
        )

    return None
