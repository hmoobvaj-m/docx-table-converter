"""Linearize recognized SAP step tables without rebuilding content."""

from copy import deepcopy

from lxml import etree

from .constants import NS, w_tag
from .sap_cover import DROP_PARAGRAPH
from .sap_layout import classify_sap_layout, style, text

MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

NAMESPACES = {
    **NS,
    "mc": MC,
}


def xp(node, expression):
    return etree.XPath(expression, namespaces=NAMESPACES)(node)


def margin_spacer(paragraph):
    """Recognize empty margin paragraphs with formatting only."""

    if style(paragraph) not in (None, "Margin"):
        return False

    if any(child.tag != w_tag("pPr") for child in paragraph):
        return False

    allowed = {
        w_tag(name)
        for name in (
            "pPr",
            "pStyle",
            "rPr",
            "rFonts",
            "sz",
            "szCs",
            "b",
            "i",
            "color",
            "highlight",
            "lang",
            "noProof",
            "spacing",
            "jc",
            "autoSpaceDE",
            "autoSpaceDN",
            "adjustRightInd",
            "tabs",
            "tab",
            "ind",
        )
    }

    return all(node.tag in allowed for node in paragraph.iterdescendants())


def validate_compatibility(table):
    """Allow recognized inline compatibility representations."""

    if xp(
        table,
        ".//w:txbxContent | .//wp:anchor",
    ):
        raise ValueError("Floating objects or text boxes require review.")

    for wrapper in xp(table, ".//mc:AlternateContent"):
        if (
            wrapper.getparent().tag != w_tag("r")
            or [node.tag for node in wrapper]
            != [
                f"{{{MC}}}Choice",
                f"{{{MC}}}Fallback",
            ]
            or [node.tag for node in wrapper[0]] != [w_tag("drawing")]
            or [node.tag for node in wrapper[1]] != [w_tag("pict")]
            or len(xp(wrapper[0], "./w:drawing/wp:inline")) != 1
            or len(wrapper[0][0]) != 1
            or xp(wrapper, ".//mc:AlternateContent")
            or xp(wrapper, ".//w:p | .//w:object")
        ):
            raise ValueError("Unsupported instructional compatibility wrapper.")


def plan_instructional(table):
    """Preserve row order and associate margin values with instructions."""

    candidate = classify_sap_layout(table)

    if candidate is None or candidate["kind"] != "SAP_INSTRUCTIONAL_LAYOUT":
        raise ValueError("Expected a recognized SAP instructional layout.")

    validate_compatibility(table)

    plan = []

    for row_index, row in enumerate(table.findall(w_tag("tr"))):
        cells = row.findall(w_tag("tc"))

        if len(cells) == 1:
            # Classification has authorized only EAM's merged spacer row.
            # Keep its paragraph intact; it is not a supplemental list item.
            if row_index != 2:
                raise ValueError("Unexpected single-cell instructional row.")
            plan.extend((p, None) for p in cells[0].findall(w_tag("p")))
            continue

        main, margin = cells

        # Preserve main-column paragraphs in their original order.
        plan.extend((p, None) for p in main.findall(w_tag("p")))

        # Process supplemental content after the associated instructions.
        for p in margin.findall(w_tag("p")):
            if row_index < 2:
                # Heading and task/time metadata.
                level = None

            elif margin_spacer(p):
                level = DROP_PARAGRAPH

            elif (
                style(p) in (None, "Margin")
                and text(p)
                and not xp(
                    p,
                    ".//w:drawing | .//w:pict | "
                    ".//w:fldChar | .//w:fldSimple | "
                    ".//w:instrText",
                )
            ):
                level = 0

            else:
                # Preserve graphics, fields and unfamiliar markup.
                level = None

            plan.append((p, level))

    return plan


def standalone_bullet_levels(levels):
    """Derive a standalone bullet from the approved reference."""

    level = deepcopy(levels[1])

    level.set(w_tag("ilvl"), "0")

    restart = level.find(w_tag("lvlRestart"))

    if restart is not None:
        level.remove(restart)

    return (level,)


def align_margin(paragraph):
    """Prevent original margin alignment overriding list alignment."""

    props = paragraph.find(w_tag("pPr"))

    jc = props.find(w_tag("jc"))

    if jc is None:
        jc = etree.Element(w_tag("jc"))

        later = {
            w_tag(name)
            for name in (
                "textDirection",
                "textAlignment",
                "textboxTightWrap",
                "outlineLvl",
                "divId",
                "cnfStyle",
                "rPr",
                "sectPr",
                "pPrChange",
            )
        }

        index = next(
            (i for i, child in enumerate(props) if child.tag in later),
            len(props),
        )

        props.insert(index, jc)

    jc.set(w_tag("val"), "left")
