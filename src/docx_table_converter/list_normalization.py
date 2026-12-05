"""Split verified supplemental values into native list paragraphs."""

import re
from copy import deepcopy

from lxml import etree

from .constants import NS, w_tag

W14 = "http://schemas.microsoft.com/office/word/2010/wordml"

VALUE = re.compile(r"[A-Z0-9#*]+(?:[.,/-][A-Z0-9#*]+)*")


def xp(node, expression):
    return node.xpath(expression, namespaces=NS)


def standalone_bullet_ids(numbering, generated_ids):
    abstracts = {
        a.get(w_tag("abstractNumId"))
        for a in numbering.findall(w_tag("abstractNum"))
        if xp(a, "./w:multiLevelType/@w:val") == ["singleLevel"]
        and xp(a, "./w:lvl/@w:ilvl") == ["0"]
        and xp(a, "./w:lvl/w:numFmt/@w:val") == ["bullet"]
        and not xp(a, ".//w:lvlPicBulletId | .//w:pStyle")
    }

    return {
        n.get(w_tag("numId"))
        for n in numbering.findall(w_tag("num"))
        if n.get(w_tag("numId")) in {str(i) for i in generated_ids}
        and len(n) == 1
        and xp(n, "./w:abstractNumId/@w:val")
        and xp(n, "./w:abstractNumId/@w:val")[0] in abstracts
    }


def split_values(paragraph):
    """Return detached replacements, or None for ambiguous markup."""

    props = paragraph.find(w_tag("pPr"))

    if props is None or any(
        c.tag
        not in {
            w_tag(k)
            for k in (
                "pStyle",
                "numPr",
                "jc",
                "rPr",
                "ind",
                "spacing",
                "contextualSpacing",
            )
        }
        for c in props
    ):
        return None

    if xp(
        paragraph,
        ".//w:pPrChange | .//w:rPrChange",
    ):
        return None

    groups = [[]]

    for run in paragraph:
        if run is props:
            continue

        if run.tag != w_tag("r"):
            return None

        rpr = run.find(w_tag("rPr"))
        chunk = None

        for child in run:
            if child is rpr:
                continue

            if child.tag == w_tag("br") and not child.attrib and len(child) == 0:
                groups.append([])
                chunk = None

            elif child.tag == w_tag("t") and len(child) == 0:
                if chunk is None:
                    chunk = etree.Element(
                        w_tag("r"),
                        attrib=run.attrib,
                    )

                    if rpr is not None:
                        chunk.append(deepcopy(rpr))

                    groups[-1].append(chunk)

                chunk.append(deepcopy(child))

            else:
                return None

        if not any(
            c.tag
            in {
                w_tag("t"),
                w_tag("br"),
            }
            for c in run
        ):
            return None

    if len(groups) < 2 or not all(
        VALUE.fullmatch(
            "".join(t.text or "" for r in group for t in r.findall(w_tag("t")))
        )
        for group in groups
    ):
        return None

    result = []

    for i, group in enumerate(groups):
        p = etree.Element(
            w_tag("p"),
            attrib=paragraph.attrib,
        )

        if i:
            for name in ("paraId", "textId"):
                p.attrib.pop(
                    f"{{{W14}}}{name}",
                    None,
                )

        p.append(deepcopy(props))
        p.extend(group)

        result.append(p)

    return result


def normalize_multiline_lists(
    root,
    numbering,
    generated_ids,
):
    allowed = standalone_bullet_ids(
        numbering,
        generated_ids,
    )

    split = added = skipped = 0

    for p in xp(
        root,
        "./w:body/w:p[w:pPr/w:numPr][.//w:br]",
    ):
        ids = xp(
            p,
            "./w:pPr/w:numPr/w:numId/@w:val",
        )

        if len(ids) != 1 or ids[0] not in allowed:
            continue

        if xp(
            p,
            "./w:pPr/w:numPr/w:ilvl/@w:val",
        ) not in ([], ["0"]):
            continue

        replacements = split_values(p)

        if replacements is None:
            skipped += 1
            continue

        parent = p.getparent()
        index = parent.index(p)

        parent.remove(p)

        for offset, item in enumerate(replacements):
            parent.insert(index + offset, item)

        split += 1
        added += len(replacements) - 1

    return {
        "multiline_paragraphs_split": split,
        "multiline_items_added": added,
        "multiline_paragraphs_skipped": skipped,
    }
