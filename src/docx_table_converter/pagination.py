"""Normalize verified SAP section-boundary page breaks."""

import re

from lxml import etree

from .constants import NS, w_tag

MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"


def xp(node, expression):
    return etree.XPath(expression, namespaces={**NS, "mc": MC})(node)


def simple_properties(p):
    props = p.findall(w_tag("pPr"))

    return len(props) <= 1 and all(
        child.tag
        in {
            w_tag("spacing"),
            w_tag("jc"),
        }
        and len(child) == 0
        for prop in props
        for child in prop
    )


def break_run(run):
    return (
        run.tag == w_tag("r")
        and len(run.findall(w_tag("br"))) == 1
        and all(
            len(c) == 0
            and (
                (c.tag == w_tag("br") and c.attrib == {w_tag("type"): "page"})
                or (c.tag == w_tag("lastRenderedPageBreak") and not c.attrib)
            )
            for c in run
        )
    )


def empty_spacer(p):
    return (
        p.tag == w_tag("p")
        and simple_properties(p)
        and all(c.tag == w_tag("pPr") for c in p)
    )


def standalone_break(p):
    return (
        p.tag == w_tag("p")
        and simple_properties(p)
        and len(p.findall(w_tag("r"))) == 1
        and all(c.tag == w_tag("pPr") or break_run(c) for c in p)
    )


def section_heading(p):
    if p.tag != w_tag("p"):
        return False

    if xp(p, "./w:pPr/w:pStyle/@w:val") != ["Heading1"]:
        return False

    if xp(
        p,
        "./w:pPr/w:sectPr | " "./w:pPr/w:pageBreakBefore | " ".//w:br[@w:type='page']",
    ):
        return False

    title = " ".join("".join(xp(p, ".//w:t/text()")).split())

    return bool(
        re.fullmatch(
            r"Process Overview|" r"Step\s+\d+\s*:\s*.+|" r"(?:\w+\s+)*Challenge",
            title,
            re.I,
        )
    )


def graphic_breaks(p):
    if p.tag != w_tag("p") or not simple_properties(p):
        return ()

    runs = [c for c in p if c.tag != w_tag("pPr")]

    if len(runs) != 3 or not all(break_run(r) for r in runs[:2]):
        return ()

    graphic = runs[2]

    if graphic.tag != w_tag("r"):
        return ()

    wrappers = xp(graphic, "./mc:AlternateContent")

    if len(wrappers) != 1 or any(
        c.tag
        not in {
            w_tag("rPr"),
            f"{{{MC}}}AlternateContent",
        }
        for c in graphic
    ):
        return ()

    if xp(
        graphic,
        ".//w:t | .//w:txbxContent | " ".//wp:anchor | .//@r:* | .//w:br",
    ):
        return ()

    if (
        len(
            xp(
                graphic,
                "./mc:AlternateContent/" "mc:Choice/w:drawing/wp:inline",
            )
        )
        != 1
        or len(
            xp(
                graphic,
                "./mc:AlternateContent/" "mc:Fallback/w:pict/v:rect",
            )
        )
        != 1
        or xp(
            graphic,
            ".//a:graphicData/@uri",
        )
        != [WPS]
        or xp(
            graphic,
            ".//a:prstGeom/@prst",
        )
        != ["rect"]
        or xp(
            graphic,
            ".//v:rect/@fillcolor",
        )
        != ["#943634"]
    ):
        return ()

    return tuple(runs[:2])


def normalize_pagination(root):
    body = root.find(w_tag("body"))

    if body is None or xp(body, ".//w:tbl"):
        raise ValueError("Pagination normalization requires " "a table-free body.")

    paragraphs = list(body)
    plans = []

    for i, p in enumerate(paragraphs):
        breaks = graphic_breaks(p)

        if not breaks or i == 0:
            continue

        j = i + 1
        after = []

        if j < len(paragraphs) and empty_spacer(paragraphs[j]):
            after.append(paragraphs[j])
            j += 1

        if j >= len(paragraphs) or not section_heading(paragraphs[j]):
            continue

        k = i - 1
        before = []

        while k >= 0 and empty_spacer(paragraphs[k]):
            before.append(paragraphs[k])
            k -= 1

        if k >= 0 and standalone_break(paragraphs[k]):
            before.append(paragraphs[k])
            k -= 1

            while k >= 0 and empty_spacer(paragraphs[k]):
                before.append(paragraphs[k])
                k -= 1

        plans.append((p, breaks, before, after))

    removed = {p for _, _, b, a in plans for p in b + a}

    markers = {p for p, _, _, _ in plans}

    if removed & markers or len(removed) != sum(
        len(b) + len(a) for _, _, b, a in plans
    ):
        raise ValueError("Overlapping pagination transformations.")

    # Capture unaffected blocks for exact comparison.
    untouched = [
        (p, etree.tostring(p)) for p in paragraphs if p not in removed | markers
    ]

    graphics = [(p, etree.tostring(p[-1])) for p, _, _, _ in plans]

    count = 0

    for p, breaks, before, after in plans:
        count += len(breaks) + sum(standalone_break(n) for n in before)

        for run in breaks:
            p.remove(run)

        for spacer in before + after:
            body.remove(spacer)

        props = p.find(w_tag("pPr"))

        if props is None:
            props = etree.Element(w_tag("pPr"))
            p.insert(0, props)

        # Preserve OOXML paragraph-property ordering.
        props.insert(
            0,
            etree.Element(w_tag("keepNext")),
        )

        props.insert(
            1,
            etree.Element(w_tag("pageBreakBefore")),
        )

    if (
        list(body) != [p for p in paragraphs if p not in removed]
        or any(etree.tostring(p) != xml for p, xml in untouched)
        or any(etree.tostring(p[-1]) != xml for p, xml in graphics)
    ):
        raise ValueError(
            "Unexpected content change during " "pagination normalization."
        )

    return {
        "pagination_boundaries_normalized": len(plans),
        "pagination_hard_breaks_removed": count,
        "pagination_spacers_removed": len(removed),
        "pagination_hard_breaks_remaining": len(xp(body, ".//w:br[@w:type='page']")),
    }
