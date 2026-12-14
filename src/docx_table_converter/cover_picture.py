"""Recognize one supported floating cover-picture layout."""

import re
from copy import deepcopy
from dataclasses import dataclass

from lxml import etree

from .constants import NS, w_tag


A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
DECOR = "http://schemas.microsoft.com/office/drawing/2017/decorative"
EXT = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"

NAMESPACES = {
    **NS,
    "a": A,
    "pic": PIC,
    "adec": DECOR,
}


def wp(name):
    return f"{{{NS['wp']}}}{name}"


def xp(node, expression):
    return node.xpath(
        expression,
        namespaces=NAMESPACES,
    )


def plain_text(p):
    return " ".join(
        "".join(
            xp(p, "./w:r/w:t/text()")
        ).split()
    )


def style(p):
    return xp(
        p,
        "./w:pPr/w:pStyle/@w:val",
    )


def plain_text_paragraph(p):
    return (
        all(
            c.tag in {
                w_tag("pPr"),
                w_tag("r"),
            }
            for c in p
        )
        and all(
            c.tag in {
                w_tag("rPr"),
                w_tag("t"),
            }
            for r in p.findall(w_tag("r"))
            for c in r
        )
    )


def decorative(node):
    return (
        not node.get("descr")
        and not node.get("title")
        and xp(
            node,
            f"./a:extLst/a:ext[@uri='{EXT}']"
            "/adec:decorative/@val",
        ) == ["1"]
    )


def inline_from_anchor(anchor):
    """Return an inline copy of the supported picture, or reject it."""

    expected = (
        "simplePos",
        "positionH",
        "positionV",
        "extent",
        "effectExtent",
        "wrapNone",
        "docPr",
        "cNvGraphicFramePr",
    )

    if [c.tag for c in anchor] != [
        *(wp(n) for n in expected),
        f"{{{A}}}graphic",
    ]:
        raise ValueError(
            "Unsupported cover picture children."
        )

    distances = {
        "distT",
        "distB",
        "distL",
        "distR",
    }

    positioning = {
        "simplePos",
        "relativeHeight",
        "behindDoc",
        "locked",
        "layoutInCell",
        "allowOverlap",
    }

    anchor_id = f"{{{WP14}}}anchorId"
    edit_id = f"{{{WP14}}}editId"

    if set(anchor.attrib) - (
        distances
        | positioning
        | {anchor_id, edit_id}
    ):
        raise ValueError(
            "Unsupported cover picture attributes."
        )

    (
        simple,
        horizontal,
        vertical,
        extent,
        effect,
        wrap,
        docpr,
        locks,
        graphic,
    ) = anchor

    # Only discard known positioning markup, never its
    # arbitrary descendants.
    if (
        len(simple)
        or set(simple.attrib) != {"x", "y"}
        or len(wrap)
        or wrap.attrib
        or any(
            (n.text or "").strip()
            for n in (
                simple,
                horizontal,
                vertical,
                wrap,
            )
        )
        or any(
            set(n.attrib) != {"relativeFrom"}
            or len(n) != 1
            or n[0].tag != wp("posOffset")
            or len(n[0])
            or n[0].attrib
            or not re.fullmatch(
                r"-?\d+",
                (n[0].text or "").strip(),
            )
            for n in (
                horizontal,
                vertical,
            )
        )
        or anchor.get("behindDoc") != "0"
        or anchor.get("locked") != "0"
        or not all(
            re.fullmatch(
                r"[1-9]\d*",
                extent.get(k, ""),
            )
            for k in ("cx", "cy")
        )
    ):
        raise ValueError(
            "Unsupported cover picture positioning."
        )

    pictures = xp(
        graphic,
        f"./a:graphicData[@uri='{PIC}']/pic:pic",
    )

    records = xp(
        graphic,
        "./a:graphicData/pic:pic/"
        "pic:nvPicPr/pic:cNvPr",
    )

    embeds = xp(
        graphic,
        ".//a:blip/@r:embed",
    )

    if (
        len(graphic) != 1
        or len(graphic[0]) != 1
        or len(pictures) != 1
        or len(records) != 1
        or len(embeds) != 1
        or not embeds[0]
        or xp(graphic, ".//@r:link")
        or not decorative(docpr)
        or not decorative(records[0])
        or xp(
            anchor,
            ".//w:t | .//w:drawing | .//w:object | "
            ".//a:hlinkClick | .//a:hlinkHover",
        )
    ):
        raise ValueError(
            "Expected a standalone embedded "
            "decorative cover picture."
        )

    inline = etree.Element(wp("inline"))

    for key, value in anchor.attrib.items():
        if key in distances | {anchor_id}:
            inline.set(key, value)

    # editId must be changed or removed when positioning
    # is edited.
    for child in (
        extent,
        effect,
        docpr,
        locks,
        graphic,
    ):
        inline.append(deepcopy(child))

    inline.tail = anchor.tail

    return inline


@dataclass(frozen=True)
class CoverPicturePlan:
    paragraph: object
    date: object
    anchor: object
    inline: object


def plan_cover_picture(table):
    """Match the observed four-column cover with date and trailing picture."""

    rows = table.findall(w_tag("tr"))

    if len(rows) != 1:
        return None

    cells = rows[0].findall(w_tag("tc"))

    if (
        len(cells) != 4
        or len(xp(table, ".//wp:anchor")) != 1
    ):
        return None

    paragraphs = cells[0].findall(w_tag("p"))

    if len(paragraphs) < 4:
        return None

    label, date, blank, picture = paragraphs[-4:]

    if (
        style(label) != ["Heading2Cover"]
        or plain_text(label).casefold() != "last update"
        or style(date) != ["Heading2Cover"]
        or not plain_text_paragraph(label)
        or not plain_text_paragraph(date)
        or not re.fullmatch(
            r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
            r"\.? \d{4}",
            plain_text(date),
            re.I,
        )
        or style(blank) != ["Text2Cover"]
        or [c.tag for c in blank] != [
            w_tag("pPr"),
        ]
        or style(picture)
        or [c.tag for c in picture] != [
            w_tag("pPr"),
            w_tag("r"),
        ]
        or [c.tag for c in picture[-1]] != [
            w_tag("rPr"),
            w_tag("drawing"),
        ]
    ):
        return None

    drawing = picture[-1][-1]

    if [c.tag for c in drawing] != [
        wp("anchor"),
    ]:
        return None

    anchor = drawing[0]

    try:
        inline = inline_from_anchor(anchor)

    except ValueError:
        return None

    return CoverPicturePlan(
        picture,
        date,
        anchor,
        inline,
    )


def apply_cover_picture(plan):
    """Apply the authorized positioning and metadata-style changes."""

    plan.anchor.getparent().replace(
        plan.anchor,
        plan.inline,
    )

    plan.date.find(
        f"{w_tag('pPr')}/{w_tag('pStyle')}"
    ).set(
        w_tag("val"),
        "Text2Cover",
    )
