"""Normalize recognized SAP headings and section metadata."""

import re
from copy import deepcopy

from lxml import etree

from .constants import NS, w_tag


def xp(node, expression):
    return node.xpath(expression, namespaces=NS)


def text(p):
    return "".join(xp(p, ".//w:t/text()")).strip()


def style(p):
    return xp(p, "./w:pPr/w:pStyle/@w:val")


def only_tags(nodes, names):
    allowed = {
        w_tag(name) for name in names.split()
    }

    return all(node.tag in allowed for node in nodes)


def style_node(styles, name):
    matches = xp(
        styles,
        f"./w:style[@w:type='paragraph'][@w:styleId='{name}']",
    )

    if len(matches) != 1:
        raise ValueError(
            f"Missing or ambiguous paragraph style: {name}"
        )

    return matches[0]


def heading_profile(reference, destination):
    normal = style_node(reference, "Normal")

    fonts = normal.find(
        f"{w_tag('rPr')}/{w_tag('rFonts')}"
    )

    if fonts is None or not all(
        fonts.get(w_tag(k))
        for k in ("ascii", "hAnsi")
    ):
        raise ValueError(
            "Missing reference heading font."
        )

    profiles = {}

    for level in (1, 2):
        name = f"Heading{level}"

        ref = style_node(reference, name)
        dest = style_node(destination, name)

        for node in (ref, dest):
            if xp(
                node,
                "./w:pPr/w:outlineLvl/@w:val",
            ) != [str(level - 1)]:
                raise ValueError(
                    f"Unexpected outline level for {name}."
                )

        sizes = {}

        for key in ("sz", "szCs"):
            values = xp(
                ref, f"./w:rPr/w:{key}/@w:val"
            )

            if len(values) != 1 or not values[0].isdigit():
                raise ValueError(
                    f"Missing reference size for {name}."
                )

            sizes[key] = values[0]

        spacing = ref.find(
            f"{w_tag('pPr')}/{w_tag('spacing')}"
        )

        if spacing is None:
            raise ValueError(
                f"Missing reference spacing for {name}."
            )

        profiles[name] = (sizes, spacing)

    after = xp(
        reference,
        "./w:docDefaults/w:pPrDefault/"
        "w:pPr/w:spacing/@w:after",
    )

    if len(after) != 1 or not after[0].isdigit():
        raise ValueError(
            "Missing reference paragraph spacing."
        )

    return fonts, profiles, after[0]


def heading_safe(p, title=False):
    props = p.find(w_tag("pPr"))

    allowed = (
        "pStyle keepNext ind outlineLvl rPr"
        if title
        else "pStyle"
    )

    return (
        props is not None
        and only_tags(props, allowed)
        and only_tags(
            p, "pPr r bookmarkStart bookmarkEnd"
        )
        and bool(text(p))
        and bool(p.findall(w_tag("r")))
        and all(
            only_tags(r, "rPr t")
            for r in p.findall(w_tag("r"))
        )
        and only_tags(
            xp(p, "./w:r/w:rPr/*"),
            "rFonts",
        )
        and not xp(p, ".//w:rPrChange")
    )


def apply_heading(p, name, fonts, profile):
    props = p.find(w_tag("pPr"))

    props.find(w_tag("pStyle")).set(
        w_tag("val"), name
    )

    sizes, spacing = profile

    later = {
        w_tag(k)
        for k in ("ind", "outlineLvl", "rPr")
    }

    index = next(
        (
            i for i, child in enumerate(props)
            if child.tag in later
        ),
        len(props),
    )

    props.insert(index, deepcopy(spacing))

    for run in p.findall(w_tag("r")):
        rpr = run.find(w_tag("rPr"))

        if rpr is None:
            rpr = etree.Element(w_tag("rPr"))
            run.insert(0, rpr)

        rf = rpr.find(w_tag("rFonts"))

        if rf is None:
            rf = etree.SubElement(
                rpr, w_tag("rFonts")
            )

        for key in ("ascii", "hAnsi"):
            rf.attrib.pop(
                w_tag(key + "Theme"), None
            )

            rf.set(
                w_tag(key),
                fonts.get(w_tag(key)),
            )

        for key in ("b", "bCs", "i", "iCs"):
            value = (
                "1"
                if name == "Heading1"
                and key in ("b", "bCs")
                else "0"
            )

            etree.SubElement(
                rpr,
                w_tag(key),
                {w_tag("val"): value},
            )

        for key, value in sizes.items():
            etree.SubElement(
                rpr,
                w_tag(key),
                {w_tag("val"): value},
            )


def spacer(p):
    return (
        p.tag == w_tag("p")
        and only_tags(p, "pPr")
        and only_tags(
            p.iterdescendants(),
            "pPr rPr rFonts szCs sz spacing jc "
            "autoSpaceDE autoSpaceDN adjustRightInd "
            "tabs tab ind",
        )
    )


def time_safe(p):
    if (
        p.tag != w_tag("p")
        or not re.fullmatch(
            r"Time\s+\d+\s+min",
            text(p),
            re.I,
        )
    ):
        return False

    props = p.find(w_tag("pPr"))

    return (
        props is not None
        and only_tags(
            props,
            "tabs spacing ind jc rPr autoSpaceDE "
            "autoSpaceDN adjustRightInd",
        )
        and only_tags(p, "pPr r")
        and not xp(p, ".//w:rPrChange")
        and all(
            only_tags(r, "rPr t")
            for r in p.findall(w_tag("r"))
        )
        and xp(
            p, "./w:pPr/w:jc/@w:val"
        ) == ["right"]
    )


def metadata_time(block, title):
    if re.match(
        r"^Step\s+\d+\s*:", title, re.I
    ):
        labels = (
            "Task ",
            "Short Description ",
            "Name (Position)",
        )

        if len(block) >= 4 and all(
            text(p).startswith(label)
            for p, label in zip(block, labels)
        ):
            return block[3]

    elif title.casefold() == "process overview":
        labels = (
            "Learning Objective",
            "Scenario",
            "Employees involved",
        )

        if len(block) >= 4 and all(
            text(p).startswith(label)
            for p, label in zip(block, labels)
        ):
            return next(
                (
                    p for p in block[3:]
                    if not spacer(p)
                    and not xp(p, "./w:pPr/w:numPr")
                ),
                None,
            )

    elif len(block) >= 2 and text(
        block[0]
    ).startswith("Learning Objective"):
        return block[1]

    return None


def normalize_sections(
    root,
    destination_styles,
    reference_styles,
):
    body = root.find(w_tag("body"))

    if body is None or xp(body, ".//w:tbl"):
        raise ValueError(
            "Section formatting requires a table-free body."
        )

    paragraphs = list(body)

    headings = [
        i for i, p in enumerate(paragraphs)
        if p.tag == w_tag("p")
        and style(p) == ["Heading1"]
        and heading_safe(p)
        and re.fullmatch(
            r"Process Overview|"
            r"Step\s+\d+\s*:\s*.+|"
            r"(?:\w+\s+)*Challenge",
            text(p),
            re.I,
        )
        and i > 0
        and xp(
            paragraphs[i - 1],
            "./w:pPr/w:pageBreakBefore"
            "[not(@w:val='0' or "
            "@w:val='false' or @w:val='off')]",
        )
    ]

    title = (
        paragraphs[0]
        if paragraphs
        and style(paragraphs[0]) == ["Heading1Cover"]
        and heading_safe(paragraphs[0], True)
        else None
    )

    report = {
        "section_titles_normalized": 0,
        "section_headings_normalized": 0,
        "section_times_aligned": 0,
        "section_metadata_spacers_removed": 0,
    }

    if title is None and not headings:
        return report

    fonts, profiles, after = heading_profile(
        reference_styles,
        destination_styles,
    )

    if title is not None:
        apply_heading(
            title,
            "Heading1",
            fonts,
            profiles["Heading1"],
        )

        report["section_titles_normalized"] = 1

    for position, i in enumerate(headings):
        heading = paragraphs[i]

        end = (
            headings[position + 1] - 1
            if position + 1 < len(headings)
            else len(paragraphs)
        )

        time = metadata_time(
            paragraphs[i + 1:end],
            text(heading),
        )

        apply_heading(
            heading,
            "Heading2",
            fonts,
            profiles["Heading2"],
        )

        report["section_headings_normalized"] += 1

        if time is None or not time_safe(time):
            continue

        props = time.find(w_tag("pPr"))

        for key in ("tabs", "ind", "spacing"):
            child = props.find(w_tag(key))

            if child is not None:
                props.remove(child)

        jc = props.find(w_tag("jc"))

        jc.set(w_tag("val"), "left")

        props.insert(
            props.index(jc),
            etree.Element(
                w_tag("spacing"),
                {
                    w_tag("before"): "0",
                    w_tag("after"): after,
                },
            ),
        )

        report["section_times_aligned"] += 1

        following = []
        cursor = time.getnext()

        while cursor is not None and spacer(cursor):
            following.append(cursor)
            cursor = cursor.getnext()

        if (
            cursor is not None
            and cursor.tag == w_tag("p")
            and text(cursor)
            and style(cursor) not in (
                ["Heading1"],
                ["Heading2"],
            )
        ):
            for p in following:
                body.remove(p)

            report[
                "section_metadata_spacers_removed"
            ] += len(following)

    return report
