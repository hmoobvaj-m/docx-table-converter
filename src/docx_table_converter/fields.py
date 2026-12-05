"""Configure the recognized SAP TOC without recalculating fields."""

from collections import Counter
from dataclasses import dataclass, field

from lxml import etree

from .constants import NS, w_tag

ORIGINAL = r'TOC \o "1-3" \h \z \u'
TARGET = r'TOC \o "2-2" \h \z'

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def xp(node, expression):
    return etree.XPath(expression, namespaces=NS)(node)


@dataclass
class ComplexField:
    begin: etree._Element
    nested: bool
    instructions: list = field(default_factory=list)
    links: list = field(default_factory=list)
    separated: bool = False

    @property
    def code(self):
        return "".join(n.text or "" for n in self.instructions).strip()


def complex_fields(body):
    stack = []
    complete = []

    for node in xp(
        body,
        ".//w:fldChar | .//w:instrText | .//w:hyperlink",
    ):
        if node.tag == w_tag("fldChar"):
            kind = node.get(w_tag("fldCharType"))

            if kind == "begin":
                stack.append(ComplexField(node, bool(stack)))

            elif kind == "separate" and stack and not stack[-1].separated:
                stack[-1].separated = True

            elif kind == "end" and stack:
                complete.append(stack.pop())

            else:
                raise ValueError("Malformed complex field boundaries.")

        elif node.tag == w_tag("instrText"):
            if not stack or stack[-1].separated:
                raise ValueError("Unexpected field instruction.")

            stack[-1].instructions.append(node)

        elif stack and stack[-1].separated:
            stack[-1].links.append(node)

    if stack:
        raise ValueError("Unclosed complex field.")

    return complete


def configure_toc(root):
    body = root.find(w_tag("body"))

    if body is None or xp(body, ".//w:tbl"):
        raise ValueError("TOC configuration requires a table-free body.")

    if any(code.split()[:1] == ["TOC"] for code in xp(body, ".//w:fldSimple/@w:instr")):
        raise ValueError("Simple TOC fields require manual review.")

    tocs = [f for f in complex_fields(body) if f.code.split()[:1] == ["TOC"]]

    if len(tocs) != 1:
        raise ValueError("Expected exactly one complex TOC field.")

    toc = tocs[0]

    if (
        toc.nested
        or not toc.separated
        or len(toc.instructions) != 1
        or toc.code not in (ORIGINAL, TARGET)
    ):
        raise ValueError("Unsupported TOC field configuration.")

    if toc.begin.get(w_tag("fldLock"), "0") not in ("0", "false", "off"):
        raise ValueError("TOC field is locked.")

    headings = xp(
        body,
        "./w:p[w:pPr/w:pStyle[@w:val='Heading2']]",
    )

    titles = xp(
        body,
        "./w:p[w:pPr/w:pStyle[@w:val='Heading1']]",
    )

    if len(titles) != 1 or titles[0] is not body[0] or not headings:
        raise ValueError("Normalize the document heading hierarchy first.")

    anchors = [link.get(w_tag("anchor")) for link in toc.links]

    counts = Counter(xp(body, ".//w:bookmarkStart/@w:name"))

    if (
        len(anchors) != len(headings)
        or not all(anchors)
        or len(set(anchors)) != len(anchors)
    ):
        raise ValueError("TOC entries do not match the heading count.")

    for heading, anchor in zip(headings, anchors):
        if (
            counts[anchor] != 1
            or anchor
            not in xp(
                heading,
                ".//w:bookmarkStart/@w:name",
            )
            or xp(
                heading,
                "./w:pPr/w:outlineLvl/@w:val",
            )
            not in ([], ["1"])
        ):
            raise ValueError("TOC bookmark does not match its heading.")

    changed = toc.code != TARGET

    toc.instructions[0].text = f" {TARGET} "

    toc.instructions[0].set(XML_SPACE, "preserve")

    toc.begin.set(w_tag("dirty"), "true")

    return {
        "toc_fields_reconfigured": int(changed),
        "toc_entries_verified": len(anchors),
        "toc_refresh_required": True,
    }
