"""Apply reference typography only to generated, text-only lists."""

from lxml import etree

from .constants import NS, w_tag

STYLES_PART = "word/styles.xml"


def xp(node, expression):
    return etree.XPath(expression, namespaces=NS)(node)


def val(node, name):
    child = node.find(w_tag(name))
    return None if child is None else child.get(w_tag("val"))


def reference_profile(styles):
    """Resolve supported reference properties through basedOn."""

    chain = []
    seen = set()
    style_id = "ListParagraph"

    while style_id:
        matches = xp(styles, "./w:style[@w:type='paragraph']")

        matches = [s for s in matches if s.get(w_tag("styleId")) == style_id]

        if len(matches) != 1 or style_id in seen:
            raise ValueError("Invalid reference list style inheritance.")

        seen.add(style_id)
        chain.append(matches[0])

        style_id = val(matches[0], "basedOn")

    properties = {}

    for name, path in {
        "rFonts": "rPr",
        "sz": "rPr",
        "szCs": "rPr",
        "spacing": "pPr",
        "contextualSpacing": "pPr",
    }.items():
        nodes = xp(
            styles,
            f"./w:docDefaults/w:{path}Default/" f"w:{path}/w:{name}",
        )

        for style in reversed(chain):
            nodes += xp(style, f"./w:{path}/w:{name}")

        if nodes:
            if name in {"rFonts", "spacing"}:
                attrs = {}

                for node in nodes:
                    attrs.update(node.attrib)

                properties[name] = attrs

            else:
                properties[name] = dict(nodes[-1].attrib)

    try:
        fonts = {w_tag(k): properties["rFonts"][w_tag(k)] for k in ("ascii", "hAnsi")}

        sizes = {k: properties[k][w_tag("val")] for k in ("sz", "szCs")}

        spacing = properties["spacing"].copy()

        spacing.setdefault(w_tag("before"), "0")

        if (
            not {
                w_tag("after"),
                w_tag("line"),
                w_tag("lineRule"),
            }
            <= spacing.keys()
        ):
            raise KeyError("spacing")

        contextual = properties["contextualSpacing"]

    except KeyError as exc:
        raise ValueError("Incomplete reference list formatting.") from exc

    return {
        "fonts": fonts,
        "sizes": sizes,
        "spacing": spacing,
        "contextual": contextual,
    }


def register_style(styles, profile):
    """Register a new style without modifying existing definitions."""

    used = {s.get(w_tag("styleId")) for s in styles.findall(w_tag("style"))}

    style_id = "ListParagraph" if "ListParagraph" not in used else "ADAListParagraph"

    base = style_id
    index = 2

    while style_id in used:
        style_id = f"{base}{index}"
        index += 1

    style = etree.Element(
        w_tag("style"),
        {
            w_tag("type"): "paragraph",
            w_tag("styleId"): style_id,
            w_tag("customStyle"): "1",
        },
    )

    etree.SubElement(
        style,
        w_tag("name"),
        {
            w_tag("val"): (
                "List Paragraph"
                if style_id == "ListParagraph"
                else f"ADA List Paragraph {style_id}"
            )
        },
    )

    props = etree.SubElement(style, w_tag("pPr"))

    etree.SubElement(
        props,
        w_tag("spacing"),
        profile["spacing"],
    )

    etree.SubElement(
        props,
        w_tag("contextualSpacing"),
        profile["contextual"],
    )

    etree.SubElement(
        props,
        w_tag("jc"),
        {w_tag("val"): "left"},
    )

    run_props = etree.SubElement(style, w_tag("rPr"))

    etree.SubElement(
        run_props,
        w_tag("rFonts"),
        profile["fonts"],
    )

    for key, size in profile["sizes"].items():
        etree.SubElement(
            run_props,
            w_tag(key),
            {w_tag("val"): size},
        )

    styles.append(style)

    return style_id


def plain_list(paragraph):
    """Restrict formatting changes to supported text-only paragraphs."""

    if any(
        c.tag
        not in {
            w_tag("pPr"),
            w_tag("r"),
        }
        for c in paragraph
    ):
        return False

    return (
        bool(xp(paragraph, "./w:r/w:t"))
        and all(
            c.tag
            in {
                w_tag("rPr"),
                w_tag("t"),
                w_tag("br"),
                w_tag("lastRenderedPageBreak"),
            }
            for run in paragraph.findall(w_tag("r"))
            for c in run
        )
        and not xp(
            paragraph,
            ".//w:rStyle | "
            ".//w:rPrChange | "
            "./w:pPr/w:outlineLvl | "
            "./w:pPr/w:sectPr",
        )
    )


def bold_run(run):
    """Restore category emphasis previously inherited from SAP styles."""

    props = run.find(w_tag("rPr"))

    if props is None:
        props = etree.Element(w_tag("rPr"))
        run.insert(0, props)

    for name, preceding in [
        ("b", {"rStyle", "rFonts"}),
        ("bCs", {"rStyle", "rFonts", "b"}),
    ]:
        if props.find(w_tag(name)) is None:
            index = 0

            while index < len(props) and props[index].tag in {
                w_tag(k) for k in preceding
            }:
                index += 1

            props.insert(
                index,
                etree.Element(w_tag(name)),
            )


def normalize_generated_lists(
    root,
    styles,
    reference_styles,
    generated_ids,
):
    """Preserve existing lists and skip complex content."""

    generated_ids = {str(i) for i in generated_ids}

    candidates = []
    skipped = 0

    for p in xp(
        root,
        "./w:body/w:p[w:pPr/w:numPr]",
    ):
        props = p.find(w_tag("pPr"))
        num = props.find(w_tag("numPr"))

        if val(num, "numId") not in generated_ids:
            continue

        old_style = val(props, "pStyle")

        if old_style not in (
            None,
            "Normal",
            "Margin",
            "Heading2Cover",
            "Text2Cover",
        ) or not plain_list(p):
            skipped += 1
            continue

        candidates.append((p, old_style))

    if not candidates:
        return {
            "formatted_list_paragraphs": 0,
            "skipped_list_paragraphs": skipped,
        }

    profile = reference_profile(reference_styles)

    style_id = register_style(styles, profile)

    for p, old_style in candidates:
        props = p.find(w_tag("pPr"))
        pstyle = props.find(w_tag("pStyle"))

        if pstyle is None:
            pstyle = etree.Element(w_tag("pStyle"))
            props.insert(0, pstyle)

        pstyle.set(w_tag("val"), style_id)

        spacing = props.find(w_tag("spacing"))

        if spacing is not None:
            props.remove(spacing)

        jc = props.find(w_tag("jc"))

        if jc is not None:
            jc.set(w_tag("val"), "left")

        if old_style in (None, "Margin"):
            for rpr in xp(
                p,
                "./w:r/w:rPr | ./w:pPr/w:rPr",
            ):
                for name in ("sz", "szCs"):
                    size = rpr.find(w_tag(name))

                    if size is not None and size.get(w_tag("val")) == "16":
                        size.set(
                            w_tag("val"),
                            profile["sizes"][name],
                        )

        if old_style == "Heading2Cover":
            for run in p.findall(w_tag("r")):
                if run.find(w_tag("t")) is not None:
                    bold_run(run)

    return {
        "formatted_list_paragraphs": len(candidates),
        "skipped_list_paragraphs": skipped,
        "list_style_id": style_id,
    }
