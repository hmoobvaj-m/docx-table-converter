"""Recognize the remaining SAP layouts without general-purpose flattening."""

import re
from dataclasses import dataclass
from lxml import etree

from .constants import NS, w_tag
from .sap_layout import row_shape, text, style

STORY_HEADINGS = (
    "Company History", "Corporate Overview", "Product Strategy",
    "Manufacturing Strategy", "Distribution Network", "Partner Network", "IT Strategy",
)
CHALLENGE_PATTERN = r"(?:[\w-]+\s+)*Challenge"
DATA_HEADERS = {
    "Step 2: Change Routing": ("Component", "Operation"),
    "Step 9: Receive Goods in Inventory": ("Material", "Quantity", "SLoc"),
    "PP Challenge": ("Period", "Sales (volume)"),
}
PP_FRAME = {w_tag(k): v for k, v in {
    "hSpace": "142", "wrap": "around", "vAnchor": "text", "hAnchor": "margin", "y": "1",
}.items()}
INLINE_FRAME = {w_tag(k): v for k, v in {
    "hSpace": "0", "wrap": "auto", "vAnchor": "margin", "hAnchor": "text", "yAlign": "inline",
}.items()}
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WP14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"


def xp(node, expression):
    return node.xpath(expression, namespaces={**NS, "mc": MC})


def only(node, names):
    return all(c.tag in {w_tag(n) for n in names.split()} for c in node)


def blank(p):
    return (p.tag == w_tag("p") and only(p, "pPr") and not text(p)
            and not xp(p, ".//w:sectPr | .//w:numPr | .//w:framePr | .//w:pPrChange"))


def safe_structure(table, *, nested=False):
    """Reject hidden blocks, revisions, objects and arbitrary merges."""
    forbidden = ("sectPr ins del moveFrom moveTo pPrChange rPrChange tblPrChange "
                 "trPrChange tcPrChange cellIns cellDel cellMerge sdt customXml object "
                 "txbxContent vMerge hMerge").split()
    if any(table.find(f".//{w_tag(tag)}") is not None for tag in forbidden):
        return False
    if not only(table, "tblPr tblGrid tr"):
        return False
    for row in table.findall(w_tag("tr")):
        if not only(row, "trPr tblPrEx tc"):
            return False
        for cell in row.findall(w_tag("tc")):
            if not only(cell, "tcPr p tbl" if nested else "tcPr p"):
                return False
    return not xp(table, ".//w:tbl/w:tbl")


def heading(table):
    rows = table.findall(w_tag("tr"))
    if not rows:
        return None
    cells = rows[0].findall(w_tag("tc"))
    if len(cells) != 2 or text(cells[0]):
        return None
    ps = cells[1].findall(w_tag("p"))
    return ps[0] if len(ps) == 1 and style(ps[0]) == "Heading1" else None


def layout(table):
    rows = table.findall(w_tag("tr"))
    cells = [r.findall(w_tag("tc")) for r in rows]
    width = len(xp(table, "./w:tblGrid/w:gridCol"))
    shapes = [row_shape(r, width) for r in rows]
    return cells, shapes, width


def standard_step(table):
    cells, shapes, width = layout(table)
    h = heading(table)
    return (h is not None and width == 3 and len(cells) >= 3
            and shapes[0] == ((1, 2), 0)
            and all(s == ((2, 1), 0) for s in shapes[1:])
            and re.match(r"^Task\b", text(cells[1][0]), re.I)
            and re.fullmatch(r"Time\s+\d+\s+min", text(cells[1][1]), re.I))


def frame_allowed(frame, attributes):
    return (frame.getparent().tag == w_tag("pPr") and not len(frame)
            and not (frame.text or "").strip() and not (frame.tail or "").strip()
            and dict(frame.attrib) == attributes)


def fi_rectangle(anchor):
    """Recognize the observed empty checkbox rectangles; retain both branches.

    Position and fallback are intentionally preserved at this structural stage.
    """
    p = next(anchor.iterancestors(w_tag("p")), None)
    if p is None or text(p) or anchor.get("locked") != "0" or anchor.get("behindDoc") != "0":
        return False
    if anchor.getparent().tag != w_tag("drawing"):
        return False
    choice = anchor.getparent().getparent()
    wrapper = choice.getparent()
    if (wrapper.tag != f"{{{MC}}}AlternateContent" or len(wrapper) != 2
            or [c.tag for c in wrapper] != [f"{{{MC}}}Choice", f"{{{MC}}}Fallback"]
            or len(choice) != 1 or len(choice[0]) != 1
            or len(wrapper[1]) != 1 or wrapper[1][0].tag != w_tag("pict")):
        return False
    if xp(wrapper, ".//w:t | .//w:txbxContent | .//@r:* | .//w:object"):
        return False
    rect = xp(wrapper[1], "./w:pict/v:rect")
    names = xp(anchor, "./wp:docPr/@name")
    return (len(rect) == len(names) == 1 and not len(rect[0])
            and rect[0].get("id") == names[0]
            and re.fullmatch(r"Rectangle \d+", names[0]) is not None
            and xp(anchor, "./wp:extent/@cx") == ["144145"]
            and xp(anchor, "./wp:extent/@cy") == ["144145"]
            and xp(anchor, ".//a:graphicData/@uri") == [WPS]
            and xp(anchor, ".//a:prstGeom/@prst") == ["rect"]
            and xp(anchor, "./wp:positionH/@relativeFrom") == ["column"]
            and xp(anchor, "./wp:positionV/@relativeFrom") == ["paragraph"]
            and len(xp(anchor, "./wp:wrapNone")) == 1)


def plain_data_paragraph(p):
    return (only(p, "pPr r proofErr") and all(only(r, "rPr t lastRenderedPageBreak") for r in p.findall(w_tag("r")))
            and bool(text(p)) and not xp(p, ".//w:numPr | .//w:fldChar | .//w:instrText"))


@dataclass(frozen=True)
class DataGroup:
    headers: tuple
    records: tuple
    frames: tuple


def data_group(nested, labels):
    if not safe_structure(nested):
        return None
    cells, shapes, width = layout(nested)
    if (width != len(labels) or len(cells) < 2
            or any(s != ((1,) * width, 0) for s in shapes)
            or len(xp(nested, ".//wp:anchor | .//w:drawing | .//w:pict"))):
        return None
    ps = []
    for row in cells:
        record = []
        for cell in row:
            paragraphs = cell.findall(w_tag("p"))
            if len(paragraphs) != 1 or not plain_data_paragraph(paragraphs[0]):
                return None
            record.append(paragraphs[0])
        ps.append(tuple(record))
    if tuple(text(p) for p in ps[0]) != labels:
        return None
    frames = tuple(xp(nested, ".//w:framePr"))
    if not all(frame_allowed(f, PP_FRAME) for f in frames):
        return None
    return DataGroup(ps[0], tuple(ps[1:]), frames)


def nested_group(table):
    h = heading(table)
    if h is None or text(h) not in DATA_HEADERS or not safe_structure(table, nested=True):
        return None
    labels = DATA_HEADERS[text(h)]
    tables = xp(table, ".//w:tbl")
    if len(tables) != 1:
        return None
    nested = tables[0]
    cell = nested.getparent()
    row = cell.getparent()
    if cell.tag != w_tag("tc") or row.getparent() is not table or row.findall(w_tag("tc"))[0] is not cell:
        return None
    cells, shapes, width = layout(table)
    if text(h) == "PP Challenge":
        if (width != 4 or shapes != [((1, 3), 0), ((2, 2), 0), ((4,), 0), ((3,), 1), ((4,), 0)]
                or not re.match(r"^Learning Objective\b", text(cells[1][0]), re.I)
                or not re.fullmatch(r"Time\s+\d+\s+min", text(cells[1][1]), re.I)):
            return None
    elif not standard_step(table):
        return None
    group = data_group(nested, labels)
    if group is None or set(xp(table, ".//w:framePr")) != set(group.frames):
        return None
    if xp(table, ".//wp:anchor"):
        return None
    return group


def classify_extended(table):
    """Return an existing strategy kind or a narrow empty-layout kind."""
    h = heading(table)
    if h is None:
        return None
    title = text(h)
    if not safe_structure(table, nested=True):
        return None
    cells, shapes, width = layout(table)
    if (not title and width == 2 and shapes == [((1, 1), 0)]
            and all(len(c.findall(w_tag("p"))) == 1 and blank(c.find(w_tag("p"))) for c in cells[0])):
        return "SAP_EMPTY_HEADING_LAYOUT"
    if nested_group(table) is not None:
        return "SAP_SECTION_LAYOUT" if title == "PP Challenge" else "SAP_INSTRUCTIONAL_LAYOUT"
    if xp(table, ".//w:tbl"):
        return None
    if title == "CO-CCA Challenge":
        frames = xp(table, ".//w:framePr")
        if (width == 4 and shapes == [((1, 3), 0), ((2, 1), 1), ((3,), 1), ((2, 1), 1), ((2, 1), 1)]
                and len(frames) == 1 and frames[0].getparent() is h.find(w_tag("pPr"))
                and frame_allowed(frames[0], INLINE_FRAME)
                and re.match(r"^Learning Objective\b", text(cells[1][0]), re.I)
                and re.fullmatch(r"Time\s+\d+\s+min", text(cells[1][1]), re.I)
                and not xp(table, ".//wp:anchor | .//w:numPr")):
            return "SAP_SECTION_LAYOUT"
    if standard_step(table):
        anchors = xp(table, ".//wp:anchor")
        if (len(anchors) == 1 and re.fullmatch(r"Step\s+\d+\s*:\s*.+", title)
                and fi_rectangle(anchors[0]) and not xp(table, ".//w:framePr | .//w:numPr")):
            p = next(anchors[0].iterancestors(w_tag("p")))
            if p.getparent() is cells[-1][0] and len(cells[-1][0].findall(w_tag("p"))) == 1:
                return "SAP_INSTRUCTIONAL_LAYOUT"
        if title in STORY_HEADINGS and not anchors and not xp(table, ".//w:framePr | .//w:numPr"):
            return "SAP_INSTRUCTIONAL_LAYOUT"
    return None


def permitted_native_numbering(table, plan):
    """Existing lists may stay only in unmodified main-column paragraphs."""
    allowed = {p for p, level in plan if level is None}
    for prop in xp(table, ".//w:numPr"):
        p = prop.getparent().getparent()
        cell = p.getparent()
        row = cell.getparent()
        if (p not in allowed or p.tag != w_tag("p") or cell.tag != w_tag("tc")
                or row.getparent() is not table or row.findall(w_tag("tc"))[0] is not cell
                or row in table.findall(w_tag("tr"))[:2]
                or not text(p) or len(prop.findall(w_tag("numId"))) != 1
                or not only(prop, "ilvl numId") or len(prop.findall(w_tag("ilvl"))) > 1):
            return False
    return True


def plan_extended(table):
    kind = classify_extended(table)
    if kind is None:
        return None
    from .sap_cover import DROP_PARAGRAPH
    from .sap_instructional import margin_spacer, validate_compatibility
    if kind == "SAP_EMPTY_HEADING_LAYOUT":
        return [(p, DROP_PARAGRAPH) for p in table.iter(w_tag("p"))]
    group = nested_group(table)
    # Retain the verified FI drawing/fallback; other layouts use the existing
    # inline compatibility checks on the full source table.
    if not xp(table, ".//wp:anchor"):
        validate_compatibility(table)
    else:
        # Validate the other wrappers as normal, without changing source XML.
        from copy import deepcopy
        copy = deepcopy(table)
        for anchor in xp(copy, ".//wp:anchor"):
            wrapper = anchor.getparent().getparent().getparent()
            wrapper.getparent().remove(wrapper)
        validate_compatibility(copy)
    result = []
    for i, row in enumerate(table.findall(w_tag("tr"))):
        for j, cell in enumerate(row.findall(w_tag("tc"))):
            for node in cell:
                if node.tag == w_tag("tbl") and group is not None:
                    result.extend((p, None) for p in node.iter(w_tag("p")))
                elif node.tag == w_tag("p"):
                    level = None
                    if kind == "SAP_INSTRUCTIONAL_LAYOUT" and i >= 2 and j == 1:
                        if margin_spacer(node):
                            level = DROP_PARAGRAPH
                        elif style(node) in (None, "Margin") and text(node) and not xp(
                            node, ".//w:drawing | .//w:pict | .//w:fldChar | .//w:fldSimple | .//w:instrText | .//w:numPr"):
                            level = 0
                    result.append((node, level))
    if xp(table, ".//w:numPr") and not permitted_native_numbering(table, result):
        raise ValueError("Existing numbering is not confined to preserved main paragraphs.")
    return result


def add_record_labels(group):
    """Repeat source column labels before values, preserving all original runs."""
    for record in group.records:
        for header, p in zip(group.headers, record):
            run = etree.Element(w_tag("r"))
            t = etree.SubElement(run, w_tag("t"))
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t.text = text(header) + ": "
            p.insert(1 if p.find(w_tag("pPr")) is not None else 0, run)
    for frame in group.frames:
        frame.getparent().remove(frame)
