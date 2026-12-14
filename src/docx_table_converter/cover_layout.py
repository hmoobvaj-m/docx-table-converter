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


def spacer(paragraph):
    """Recognize whitespace-only cover layout paragraphs."""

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
            "r",
            "t",
        )
    }

    return (
        paragraph.tag == w_tag("p")
        and all(node.tag in allowed for node in paragraph.iter())
        and not raw_text(paragraph).strip()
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

    require(
        all(
            node.tag in allowed_outside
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
        == [
            "Heading1Cover",
            "Text1Cover",
        ],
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
                    w_tag("rPr"),
                }
                for child in node.find(w_tag("pPr"))
            )
            and not xp(node, ".//w:rPrChange"),
            "unexpected title formatting",
        )

    return paragraphs


def align_paragraph(paragraph, heading=False):
    """Remove indentation inherited from the floating text box."""

    properties = paragraph.find(w_tag("pPr"))

    old_indent = properties.find(w_tag("ind"))

    if old_indent is not None:
        properties.remove(old_indent)

    index = 1

    if heading:
        properties.insert(
            index,
            etree.Element(w_tag("keepNext")),
        )

        index += 1

    indent = etree.Element(w_tag("ind"))

    for name in ("left", "right", "firstLine"):
        indent.set(w_tag(name), "0")

    properties.insert(index, indent)

    if heading:
        outline = etree.Element(w_tag("outlineLvl"))

        outline.set(w_tag("val"), "0")

        properties.insert(index + 1, outline)


def normalize_cover(root):
    """Normalize an explicitly converted, recognized SAP cover."""

    body = root.find(w_tag("body"))

    require(
        body is not None,
        "missing document body",
    )

    children = list(body)

    breaks = [
        index
        for index, paragraph in enumerate(children)
        if paragraph.tag == w_tag("p")
        and xp(
            paragraph,
            "./w:r/w:br[@w:type='page']",
        )
    ]

    require(
        bool(breaks),
        "missing cover page break",
    )

    end = breaks[0]
    cover = children[:end]

    require(
        all(paragraph.tag == w_tag("p") for paragraph in cover),
        "cover table must be converted first",
    )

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
        and raw_text(cover[start]).strip().casefold() == "product",
        "unexpected first metadata category",
    )

    prefix = cover[:start]

    shape_paragraphs = [paragraph for paragraph in prefix if not spacer(paragraph)]

    require(
        len(shape_paragraphs) == 2,
        "expected exactly two cover shapes",
    )

    title, description = shape(
        shape_paragraphs[0],
        "Rectangle 2",
        "D8D8D8",
        True,
    )

    shape(
        shape_paragraphs[1],
        "Rectangle 3",
        "943634",
        False,
    )

    headings = [
        cover_heading_key(raw_text(paragraph))
        for paragraph in cover[start:]
        if style(paragraph) == "Heading2Cover" and not xp(paragraph, "./w:pPr/w:numPr")
    ]

    require(
        headings
        == [
            "motivation",
            "prerequisites",
            "notes",
        ],
        "unexpected introductory sections",
    )

    stop = end

    while stop > start and spacer(children[stop - 1]):
        stop -= 1

    removed = prefix + children[stop:end]

    retained = children[start:stop] + children[end:]

    original = [fingerprint(paragraph) for paragraph in retained]

    title_runs = [
        tuple(fingerprint(child) for child in paragraph if child.tag != w_tag("pPr"))
        for paragraph in (title, description)
    ]

    # Complete structural validation before modifying the body.
    align_paragraph(title, heading=True)
    align_paragraph(description)

    for paragraph in removed:
        body.remove(paragraph)

    body.insert(0, title)
    body.insert(1, description)

    require(
        list(body)
        == [
            title,
            description,
            *retained,
        ],
        "body sequence changed",
    )

    require(
        [fingerprint(paragraph) for paragraph in retained] == original,
        "unrelated content changed",
    )

    require(
        [
            tuple(
                fingerprint(child) for child in paragraph if child.tag != w_tag("pPr")
            )
            for paragraph in (title, description)
        ]
        == title_runs,
        "title runs changed",
    )

    return {
        "cover_shapes_normalized": 2,
        "cover_spacer_paragraphs_removed": len(removed) - 2,
        "cover_title_paragraphs_promoted": 2,
    }
