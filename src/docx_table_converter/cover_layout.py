"""Normalize the verified SAP floating cover-title template."""

from lxml import etree

from .constants import NS, w_tag
from .sap_layout import cover_heading_key

MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"

NAMESPACES = {
    **NS,
    "mc": MC,
    "wps": WPS,
}


def xp(node, expression):
    return etree.XPath(expression, namespaces=NAMESPACES)(node)


def fingerprint(node):
    return (
        node.tag,
        tuple(sorted(node.attrib.items())),
        node.text,
        tuple((fingerprint(child), child.tail) for child in node),
    )


def require(condition, message):
    if not condition:
        raise ValueError(f"Unsupported SAP cover layout: {message}")


def style(paragraph):
    return next(
        iter(xp(paragraph, "./w:pPr/w:pStyle/@w:val")),
        None,
    )


def raw_text(paragraph):
    return "".join(xp(paragraph, ".//w:t/text()"))


def leading_cover_spacer(paragraph):
    """Recognize the two observed leading paragraph-only variants."""

    parent = paragraph.getparent()

    if (
        paragraph.tag != w_tag("p")
        or parent is None
        or parent.tag != w_tag("body")
        or paragraph.getprevious() is not None
        or [child.tag for child in paragraph] != [w_tag("pPr")]
    ):
        return False

    allowed_attributes = {
        w_tag(name)
        for name in (
            "rsidR",
            "rsidRPr",
            "rsidRDefault",
            "rsidP",
        )
    } | {
        "{http://schemas.microsoft.com/office/word/2010/wordml}paraId",
        "{http://schemas.microsoft.com/office/word/2010/wordml}textId",
    }

    if set(paragraph.attrib) - allowed_attributes or any(
        (node.text or "").strip()
        or (node.tail or "").strip()
        for node in paragraph.iter()
    ):
        return False

    props = paragraph[0]

    if props.attrib or len(props) != 1:
        return False

    child = props[0]

    def leaf(node, name, value):
        return (
            node.tag == w_tag(name)
            and not len(node)
            and dict(node.attrib) == {
                w_tag("val"): value,
            }
        )

    # EAM: empty paragraph with the Margin style.
    if leaf(child, "pStyle", "Margin"):
        return True

    # WM III: empty paragraph with Emphasis and disabled italics.
    return (
        child.tag == w_tag("rPr")
        and not child.attrib
        and len(child) == 2
        and leaf(child[0], "rStyle", "Emphasis")
        and leaf(child[1], "i", "0")
    )


def spacer(paragraph):
    """Recognize whitespace-only cover layout paragraphs."""

    if leading_cover_spacer(paragraph):
        return True

    allowed = {
        w_tag(name)
        for name in (
            "p",
            "pPr",
            "rPr",
            "rFonts",
            "sz",
            "szCs",
            "spacing",
            "pStyle",
            "rStyle",
            "ind",
            "r",
            "t",
        )
    }

    return (
        paragraph.tag == w_tag("p")
        and all(node.tag in allowed for node in paragraph.iter())
        and not raw_text(paragraph).strip()
        and all(
            node.get(w_tag("val")) in {
                "Heading1",
                "Text1Cover",
            }
            for node in paragraph.iter(w_tag("pStyle"))
        )
        and all(
            node.get(w_tag("val")) == "Emphasis"
            for node in paragraph.iter(w_tag("rStyle"))
        )
    )


def shape(paragraph, name, color, title_box):
    """Validate a known SAP shape and its compatibility fallback."""

    require(
        paragraph.tag == w_tag("p"),
        "expected shape paragraph",
    )

    require(
        [child.tag for child in paragraph] == [w_tag("r")],
        "shape paragraph contains other content",
    )

    run = paragraph[0]

    wrappers = xp(run, "./mc:AlternateContent")

    require(
        len(wrappers) == 1
        and all(
            child.tag
            in {
                w_tag("rPr"),
                f"{{{MC}}}AlternateContent",
            }
            for child in run
        ),
        "unexpected shape run",
    )

    wrapper = wrappers[0]

    require(
        [child.tag for child in wrapper]
        == [
            f"{{{MC}}}Choice",
            f"{{{MC}}}Fallback",
        ],
        "unexpected compatibility branches",
    )

    choice, fallback = wrapper

    require(
        choice.get("Requires") == "wps" and choice.nsmap.get("wps") == WPS,
        "unexpected shape namespace",
    )

    require(
        [child.tag for child in choice] == [w_tag("drawing")]
        and [child.tag for child in fallback] == [w_tag("pict")],
        "unexpected shape representation",
    )

    require(
        len(choice[0]) == 1 and len(fallback[0]) == 1,
        "multiple shape objects",
    )

    anchors = xp(choice, "./w:drawing/wp:anchor")
    rects = xp(fallback, "./w:pict/v:rect")

    require(
        len(anchors) == len(rects) == 1,
        "expected anchored rectangle and VML fallback",
    )

    properties = xp(anchors[0], "./wp:docPr")

    require(
        len(properties) == 1
        and properties[0].get("name") == name
        and set(properties[0].attrib) <= {"id", "name"},
        "unexpected shape identity or accessibility metadata",
    )

    require(
        rects[0].get("id") == name
        and rects[0].get("fillcolor", "").upper() == "#" + color,
        "unexpected fallback rectangle",
    )

    require(
        xp(choice, ".//a:graphicData/@uri") == [WPS]
        and xp(choice, ".//a:prstGeom/@prst") == ["rect"]
        and xp(
            choice,
            ".//wps:spPr/a:solidFill/a:srgbClr/@val",
        )
        == [color]
        and len(xp(choice, ".//wp:wrapNone")) == 1,
        "unexpected shape geometry or wrapping",
    )

    require(
        not xp(
            paragraph,
            ".//@r:* | .//a:blip | .//v:imagedata | "
            ".//w:object | .//w:sym | .//w:hyperlink | "
            ".//w:fldChar | .//w:instrText | "
            ".//w:bookmarkStart | .//w:bookmarkEnd",
        ),
        "shape contains meaningful non-text content",
    )

    require(
        not xp(
            paragraph,
            ".//@title | .//@descr | .//@alt",
        ),
        "shape contains alternative text",
    )

    boxes = [
        xp(choice, ".//w:txbxContent"),
        xp(fallback, ".//w:txbxContent"),
    ]

    allowed_outside = {
        w_tag(name)
        for name in (
            "p",
            "r",
            "rPr",
            "noProof",
            "lang",
            "drawing",
            "pict",
            "txbxContent",
        )
    }

    outer_formatting = {
        w_tag("rFonts"): {
            w_tag("ascii"),
            w_tag("hAnsi"),
            w_tag("cs"),
        },
        **{
            w_tag(name): {w_tag("val")}
            for name in ("kern", "sz", "szCs")
        },
    }

    def known_outer_formatting(node):
        attributes = outer_formatting.get(node.tag)

        if attributes is None:
            return False

        parent = node.getparent()

        return (
            parent.tag == w_tag("rPr")
            and parent.getparent() is run
            and len(node) == 0
            and not (node.text or "").strip()
            and not (node.tail or "").strip()
            and set(node.attrib) == attributes
            and all(value.strip() for value in node.attrib.values())
            and (
                node.tag == w_tag("rFonts")
                or (
                    node.get(w_tag("val")).isascii()
                    and node.get(w_tag("val")).isdecimal()
                )
            )
        )

    require(
        all(
            node.tag in allowed_outside
            or known_outer_formatting(node)
            for node in xp(
                paragraph,
                ".//w:*[not(ancestor::w:txbxContent)]",
            )
        ),
        "unrecognized Word markup outside text box",
    )

    if not title_box:
        require(
            boxes == [[], []],
            "decorative square contains a text box",
        )

        require(
            not raw_text(paragraph).strip(),
            "decorative square contains text",
        )

        return []

    require(
        all(len(group) == 1 for group in boxes),
        "expected two matching text-box representations",
    )

    primary = boxes[0][0]
    legacy = boxes[1][0]

    require(
        fingerprint(primary) == fingerprint(legacy),
        "modern and legacy text boxes differ",
    )

    paragraphs = [node for node in primary if not spacer(node)]

    require(
        [style(node) for node in paragraphs]
        in (
            ["Heading1Cover", "Text1Cover"],
            ["Heading1Cover", "Heading1Cover", "Text1Cover"],
            ["Heading1Cover", None],
        ),
        "unexpected title or description styles",
    )

    for node in paragraphs:
        require(
            node.tag == w_tag("p") and raw_text(node).strip(),
            "missing title or description",
        )

        require(
            all(
                child.tag
                in {
                    w_tag("pPr"),
                    w_tag("r"),
                }
                for child in node
            )
            and all(
                child.tag
                in {
                    w_tag("rPr"),
                    w_tag("t"),
                }
                for run in node.findall(w_tag("r"))
                for child in run
            ),
            "title contains unsupported content",
        )

        require(
            all(
                child.tag
                in {
                    w_tag("pStyle"),
                    w_tag("ind"),
                    w_tag("spacing"),
                    w_tag("rPr"),
                }
                for child in node.find(w_tag("pPr"))
            )
            and not xp(node, ".//w:rPrChange"),
            "unexpected title formatting",
        )

    return paragraphs


def align_paragraph(paragraph, heading=False):
    """Remove floating-box indentation while preserving other formatting."""

    properties = paragraph.find(w_tag("pPr"))

    old_indent = properties.find(w_tag("ind"))

    if old_indent is not None:
        properties.remove(old_indent)

    if heading:
        properties.insert(
            1,
            etree.Element(w_tag("keepNext")),
        )

    run_properties = properties.find(w_tag("rPr"))

    index = (
        properties.index(run_properties)
        if run_properties is not None
        else len(properties)
    )

    indent = etree.Element(w_tag("ind"))

    for name in ("left", "right", "firstLine"):
        indent.set(w_tag(name), "0")

    properties.insert(index, indent)

    if heading:
        outline = etree.Element(w_tag("outlineLvl"))

        outline.set(w_tag("val"), "0")

        properties.insert(index + 1, outline)


def cover_shape_pair(paragraphs):
    """Authorize only observed rectangle pairs with verified contents."""

    require(
        len(paragraphs) == 2,
        "expected exactly two cover shapes",
    )

    names = [
        xp(p, ".//wp:anchor/wp:docPr/@name")
        for p in paragraphs
    ]

    require(
        names in (
            [["Rectangle 2"], ["Rectangle 3"]],
            [["Rectangle 7"], ["Rectangle 8"]],
        ),
        "unexpected cover rectangle pair",
    )

    promoted = shape(
        paragraphs[0],
        names[0][0],
        "D8D8D8",
        True,
    )

    shape(
        paragraphs[1],
        names[1][0],
        "943634",
        False,
    )

    return promoted


def overview_heading(paragraph):
    return (
        paragraph.tag == w_tag("p")
        and style(paragraph) == "Heading1"
        and " ".join(
            raw_text(paragraph).split()
        ).casefold() in {"process overview", "company history"}
    )


def cover_end(children):
    """Accept a page break or a recognized overview, never an arbitrary table."""

    for index, node in enumerate(children):
        if node.tag == w_tag("p"):
            if (
                xp(node, "./w:r/w:br[@w:type='page']")
                or overview_heading(node)
            ):
                return index

        elif node.tag == w_tag("tbl"):
            if any(
                overview_heading(p)
                for p in node.iter(w_tag("p"))
            ):
                return index

            require(
                False,
                "cover table must be converted first",
            )

        else:
            require(
                False,
                "unexpected content before cover boundary",
            )

    require(
        False,
        "missing cover page break or overview",
    )


def normalize_cover(root):
    """Normalize a converted cover after validating the complete plan."""

    body = root.find(w_tag("body"))

    require(
        body is not None,
        "missing document body",
    )

    children = list(body)

    end = cover_end(children)

    cover = children[:end]

    numbered = [
        index
        for index, paragraph in enumerate(cover)
        if xp(
            paragraph,
            "./w:pPr/w:numPr/w:ilvl[@w:val='0']",
        )
    ]

    require(
        bool(numbered),
        "missing converted metadata list",
    )

    start = numbered[0]

    require(
        style(cover[start]) == "Heading2Cover"
        and raw_text(cover[start]).strip().casefold()
        == "product",
        "unexpected first metadata category",
    )

    prefix = cover[:start]

    promoted = cover_shape_pair([
        p for p in prefix
        if not spacer(p)
    ])

    headings = [
        cover_heading_key(raw_text(p))
        for p in cover[start:]
        if style(p) == "Heading2Cover"
        and not xp(p, "./w:pPr/w:numPr")
    ]

    require(
        headings == ["motivation", "prerequisites", "notes"]
        or (headings == ["motivation", "notes"]
            and any(style(p) == "Text2Cover" and raw_text(p).strip() == "Company Background"
                    for p in cover[start:])),
        "unexpected introductory sections",
    )

    stop = end

    while stop > start and spacer(children[stop - 1]):
        stop -= 1

    removed = prefix + children[stop:end]

    retained = children[start:stop] + children[end:]

    original = [
        fingerprint(p)
        for p in retained
    ]

    title_runs = [
        tuple(
            fingerprint(child)
            for child in p
            if child.tag != w_tag("pPr")
        )
        for p in promoted
    ]

    # All recognition and authorization checks precede mutation.
    for p in promoted:
        align_paragraph(
            p,
            heading=style(p) == "Heading1Cover",
        )

    for p in removed:
        body.remove(p)

    for index, p in enumerate(promoted):
        body.insert(index, p)

    require(
        list(body) == [*promoted, *retained],
        "body sequence changed",
    )

    require(
        [fingerprint(p) for p in retained] == original,
        "unrelated content changed",
    )

    require(
        [
            tuple(
                fingerprint(child)
                for child in p
                if child.tag != w_tag("pPr")
            )
            for p in promoted
        ] == title_runs,
        "title runs changed",
    )

    return {
        "cover_shapes_normalized": 2,
        "cover_spacer_paragraphs_removed": len(removed) - 2,
        "cover_title_paragraphs_promoted": len(promoted),
    }
