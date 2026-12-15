"""Reference-driven refinements for verified, fully linearized SAP documents.

Only paragraph/run formatting and verified pagination artifacts are changed.
Never edit field caches, drawing payloads, source numbering or header/footer parts.
"""
import re
from collections import Counter

from lxml import etree

from .constants import NS, w_tag
from .formatting import reference_profile
from .section_formatting import heading_profile, text, style
from .cover_picture import plan_cover_picture
from .sap_layout import cover_content_cells
from .fields import ORIGINAL, TARGET, complex_fields
from .remaining_layouts import frame_allowed, INLINE_FRAME

# OOXML property sequence: insert new properties in schema order without
# reordering any existing, unrelated properties.
P_ORDER = "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split()
R_ORDER = "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split()
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"


def xp(node, expression):
    return node.xpath(expression, namespaces={**NS, "mc": MC})


def prop(parent, name, attrs, order=P_ORDER):
    old = parent.findall(w_tag(name))
    if len(old) > 1:
        raise ValueError(f"Duplicate formatting property: {name}")
    if old:
        if old[0].attrib == attrs and not len(old[0]):
            return False
        index = parent.index(old[0])
        parent.remove(old[0])
    else:
        index = next((i for i, c in enumerate(parent)
                      if etree.QName(c).localname in order
                      and order.index(etree.QName(c).localname) > order.index(name)), len(parent))
    parent.insert(index, etree.Element(w_tag(name), attrs))
    return True


def set_value(parent, name, value, order=P_ORDER):
    return prop(parent, name, {w_tag("val"): value}, order)


def properties(p, name="pPr"):
    found = p.find(w_tag(name))
    if found is None:
        found = etree.Element(w_tag(name))
        p.insert(0, found)
    return found


# Only these formatting-only leaves may occur in discarded spacers or break runs.
SAFE_FORMAT = set("pPr pStyle rPr rStyle rFonts sz szCs b bCs i iCs color lang spacing jc tabs tab ind autoSpaceDE autoSpaceDN adjustRightInd contextualSpacing kern noProof".split())


def formatting_only(node):
    return all(etree.QName(c).namespace == NS["w"]
               and etree.QName(c).localname in SAFE_FORMAT
               and not (c.text or "").strip() for c in node.iter())


def empty_spacer(p):
    return (p.tag == w_tag("p") and all(c.tag == w_tag("pPr") and formatting_only(c) for c in p)
            and not (p.text or "").strip() and not any((c.tail or "").strip() for c in p.iter()))


def break_run(r):
    return (r.tag == w_tag("r") and len(r.findall(w_tag("br"))) == 1
            and all((c.tag == w_tag("rPr") and formatting_only(c))
                    or (c.tag == w_tag("br") and dict(c.attrib) == {w_tag("type"): "page"} and not len(c))
                    or (c.tag == w_tag("lastRenderedPageBreak") and not c.attrib and not len(c))
                    for c in r)
            and not any((c.text or "").strip() or (c.tail or "").strip() for c in r.iter()))


def standalone_break(p):
    return (p.tag == w_tag("p") and bool(p.findall(w_tag("r")))
            and all((c.tag == w_tag("pPr") and formatting_only(c)) or break_run(c) for c in p))


def marker(p):
    """Recognize only the red SAP section marker, not arbitrary images."""
    if p is None or p.tag != w_tag("p"):
        return None
    runs = [c for c in p if c.tag != w_tag("pPr")]
    if not runs or any(c.tag != w_tag("r") for c in runs):
        return None
    graphic = runs[-1]
    if (any(not break_run(c) for c in runs[:-1])
            or not all(c.tag == w_tag("rPr") or c.tag == f"{{{MC}}}AlternateContent" for c in graphic)
            or len(xp(graphic, "./mc:AlternateContent/mc:Choice/w:drawing/wp:inline")) != 1
            or len(xp(graphic, "./mc:AlternateContent/mc:Fallback/w:pict/v:rect")) != 1
            or xp(graphic, ".//a:graphicData/@uri") != [WPS]
            or xp(graphic, ".//a:prstGeom/@prst") != ["rect"]
            or xp(graphic, ".//v:rect/@fillcolor") != ["#943634"]
            or xp(graphic, ".//w:t | .//w:txbxContent | .//wp:anchor | .//@r:* | .//w:br")):
        return None
    if xp(p, "./w:pPr/w:sectPr | ./w:pPr/w:numPr | ./w:pPr/w:pPrChange"):
        return None
    return runs[:-1]


def normalize_boundary(body, heading):
    # A verified heading must immediately follow the red marker (possibly
    # separated by empty layout paragraphs). Never search across content.
    p = heading.getprevious()
    after = []
    while p is not None and empty_spacer(p):
        after.append(p)
        p = p.getprevious()
    breaks = marker(p)
    if breaks is None:
        return 0, 0, 0
    before = []
    cursor = p.getprevious()
    while cursor is not None and (empty_spacer(cursor) or standalone_break(cursor)):
        before.append(cursor)
        cursor = cursor.getprevious()
    # Avoid removing layout-only spacers if there is no actual duplicate break.
    # Already-normalized boundaries still benefit from trimming empty paragraphs.
    count = sum(len(xp(n, ".//w:br[@w:type='page']")) for n in before) + len(breaks)
    # Two observed cover pictures have a trailing, separate page-break run
    # immediately before the next section's own page-break marker. Remove only
    # the redundant break run, not the picture or its placement properties.
    if (cursor is not None and cursor.tag == w_tag("p")
            and len(xp(cursor, ".//w:drawing")) == 1
            and not xp(cursor, ".//w:t | .//w:pict | .//w:sym | .//w:fldChar | .//w:instrText | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:object | .//w:txbxContent")
            and not xp(cursor, "./w:pPr/w:sectPr | ./w:pPr/w:numPr")):
        runs = cursor.findall(w_tag("r"))
        if (len(runs) == 2 and break_run(runs[1])
                and all(c.tag in {w_tag("rPr"), w_tag("drawing")} for c in runs[0])
                and all(c.tag in {w_tag("pPr"), w_tag("r")} for c in cursor)):
            cursor.remove(runs[1])
            count += 1
    for r in breaks:
        p.remove(r)
    for n in before + after:
        body.remove(n)
    pp = properties(p)
    changed = set_value(pp, "keepNext", "1")
    changed |= set_value(pp, "pageBreakBefore", "1")
    # A heading must not itself force a second break after the marker.
    hpp = properties(heading)
    if hpp.find(w_tag("pageBreakBefore")) is not None:
        set_value(hpp, "pageBreakBefore", "0")
    return int(bool(count or changed or before or after)), count, len(before) + len(after)


def plain_text(p):
    return (p.tag == w_tag("p") and bool(text(p))
            and all(c.tag in {w_tag(n) for n in ("pPr", "r", "bookmarkStart", "bookmarkEnd")} or proof_marker(c) or smart_tag(c) for c in p)
            and all(c.tag in {w_tag("rPr"), w_tag("t")} or (c.tag == w_tag("lastRenderedPageBreak") and not c.attrib and not len(c)) for r in semantic_runs(p) for c in r)
            and not xp(p, ".//w:pPrChange | .//w:rPrChange | ./w:pPr/w:sectPr"))


def format_text_run(r, fonts, sizes, *, heading=False):
    rp = properties(r, "rPr")
    old = rp.find(w_tag("rFonts"))
    attrs = dict(old.attrib) if old is not None else {}
    for key in ("ascii", "hAnsi"):
        attrs.pop(w_tag(key + "Theme"), None)
        attrs[w_tag(key)] = fonts[w_tag(key)]
    prop(rp, "rFonts", attrs, R_ORDER)
    for key, value in sizes.items():
        set_value(rp, key, value, R_ORDER)
    if heading:
        # Reference headings use black text, independent of source theme.
        prop(rp, "color", {w_tag("val"): "000000"}, R_ORDER)
        for key in ("b", "bCs", "i", "iCs"):
            set_value(rp, key, "0", R_ORDER)


def format_runs(p, fonts, sizes, *, heading=False):
    for r in semantic_runs(p):
        if r.find(w_tag("t")) is not None:
            format_text_run(r, fonts, sizes, heading=heading)


def format_heading(p, fonts, profile):
    if not plain_text(p) or xp(p, "./w:pPr/w:numPr | ./w:pPr/w:framePr"):
        return False
    sizes, spacing = profile
    pp = properties(p)
    prop(pp, "spacing", dict(spacing.attrib))
    set_value(pp, "keepNext", "1")
    set_value(pp, "keepLines", "1")
    format_runs(p, fonts, sizes, heading=True)
    return True


def list_identity(p, generated_ids):
    if p.tag != w_tag("p"):
        return None
    ids = xp(p, "./w:pPr/w:numPr/w:numId/@w:val")
    level = xp(p, "./w:pPr/w:numPr/w:ilvl/@w:val") or ["0"]
    if len(ids) == 1 and ids[0] in generated_ids and len(level) == 1:
        return ids[0], level[0]
    return None


def small_list_item(p):
    return plain_text(p) and len(text(p)) <= 180


def group_lists(body, generated_ids, profile):
    """Keep short records together without chaining entire long lists."""
    groups = []
    current = []
    last_id = None
    for p in body:
        identity = list_identity(p, generated_ids)
        if identity is None or not small_list_item(p):
            if current:
                groups.append(current)
            current, last_id = [], None
            continue
        ident, level = identity
        # In a two-level list, level zero starts a new category/record.
        if current and (ident != last_id or (level == "0" and current[-1][1] == "1")):
            groups.append(current)
            current = []
        current.append((p, level))
        last_id = ident
    if current:
        groups.append(current)
    count = 0
    for group in groups:
        bounded = len(group) <= 5 and sum(len(text(p)) for p, _ in group) <= 500
        for i, (p, level) in enumerate(group):
            pp = properties(p)
            set_value(pp, "keepLines", "1")
            next_is_value = i + 1 < len(group) and level == "0" and group[i + 1][1] == "1"
            set_value(pp, "keepNext", "1" if (i + 1 < len(group) and bounded) or next_is_value else "0")
            # Apply the approved typeface/size, retaining emphasis and list IDs.
            format_runs(p, profile["fonts"], profile["sizes"])
            count += 1
    return count


def projected_cover_logo(body):
    """Project the one verified decorative MM cover picture after Notes.

    Used by the independent validator on its in-memory source tree only.
    Recognition is from the original package, never from candidate content.
    The drawing itself is unchanged; its anchor-to-inline projection is
    separately authorized by the existing SAP cover validator.
    """
    table = body.find(w_tag("tbl"))
    if table is None:
        return 0
    picture = plan_cover_picture(table)
    if picture is None:
        return 0
    cells = cover_content_cells(table.find(w_tag("tr")).findall(w_tag("tc")))
    if cells is None or len(cells) != 3:
        return 0
    last = cells[-1]
    paragraphs = last.findall(w_tag("p"))
    if (len(paragraphs) < 2 or style(paragraphs[-2]) != ["Heading2Cover"]
            or text(paragraphs[-2]).casefold() != "notes"
            or style(paragraphs[-1]) != ["Text2Cover"]
            or not plain_text(paragraphs[-1])):
        return 0
    last.append(picture.paragraph)
    return 1


def toc_heading_and_container(body):
    """Identify the actual native TOC heading from its complex field."""
    tocs = [f for f in complex_fields(body) if f.code in (ORIGINAL, TARGET)]
    if len(tocs) != 1:
        return None
    toc = tocs[0]
    first_entry = next(toc.begin.iterancestors(w_tag("p")), None)
    if first_entry is None:
        return None
    heading = first_entry.getprevious()
    if (heading is None or style(heading) != ["TOCHeading"]
            or text(heading).casefold() != "table of contents" or not plain_text(heading)):
        return None
    frames = xp(heading, "./w:pPr/w:framePr")
    if frames and (len(frames) != 1 or not frame_allowed(frames[0], INLINE_FRAME)):
        return None
    control = next(toc.begin.iterancestors(w_tag("sdt")), None)
    return heading, control if control is not None else heading


def project_toc_heading(body):
    """Authorize only deterministic paragraph properties, not TOC contents."""
    found = toc_heading_and_container(body)
    if found is None:
        return 0
    heading, _ = found
    pp = properties(heading)
    for frame in pp.findall(w_tag("framePr")):
        pp.remove(frame)
    set_value(pp, "pageBreakBefore", "1")
    set_value(pp, "keepNext", "1")
    set_value(pp, "keepLines", "1")
    return 1


def place_toc(body):
    """Use the heading itself as page boundary, avoiding an empty break page."""
    found = toc_heading_and_container(body)
    if found is None:
        return 0
    heading, target = found
    if target.getparent() is not body:
        return 0
    previous = target.getprevious()
    while previous is not None and (empty_spacer(previous) or standalone_break(previous)):
        earlier = previous.getprevious()
        body.remove(previous)
        previous = earlier
    return project_toc_heading(body)



def proof_marker(node):
    """A non-content Word spelling/grammar boundary; never delete it."""
    return (node.tag == w_tag("proofErr") and not len(node)
            and set(node.attrib) == {w_tag("type")}
            and node.get(w_tag("type")) in {"spellStart", "spellEnd", "gramStart", "gramEnd"}
            and not (node.text or "").strip() and not (node.tail or "").strip())


def instructional_runs(p):
    """Yield text-bearing runs in ordinary body prose, including hyperlinks.

    No global style rewrites. Skip fields, equations, revisions, frames,
    content controls, headings, and other non-prose containers.
    """
    if p.tag != w_tag("p") or not text(p):
        return []
    if any(s.startswith(("Heading", "TOC", "Title", "Subtitle", "Text1Cover", "Text2Cover")) for s in style(p)):
        return []
    if xp(p, "./w:pPr/w:sectPr | ./w:pPr/w:framePr | ./w:pPr/w:outlineLvl | .//w:fldChar | .//w:instrText | .//w:fldSimple | .//w:sdt | .//w:txbxContent | .//w:object | .//w:pPrChange | .//w:rPrChange | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//*[local-name()='oMath' or local-name()='oMathPara']"):
        return []
    allowed = {w_tag(n) for n in ("pPr", "r", "hyperlink", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd")}
    if any(c.tag not in allowed and not proof_marker(c) and not smart_tag(c) for c in p):
        return []
    runs = []
    for r in [*semantic_runs(p), *xp(p, "./w:hyperlink/w:r")]:
        if r.find(w_tag("t")) is None:
            continue
        # Symbols and drawing-only runs can depend on their original font.
        if xp(r, "./w:sym | ./w:drawing | ./w:pict | ./w:object"):
            continue
        runs.append(r)
    return runs


def normalize_instructional_body(body, first_heading, profile):
    count = 0
    for p in list(body)[body.index(first_heading) + 1:]:
        runs = instructional_runs(p)
        if not runs:
            continue
        for r in runs:
            format_text_run(r, profile["fonts"], profile["sizes"])
        count += 1
    return count


def _original_completion_marker(p):
    """Recognize an explicit completion label or a small unlinked square.

    Shape recognition requires both geometry and section-tail context (checked
    by group_completion_markers). Never match embedded images or text boxes.
    """
    if p is None or p.tag != w_tag("p") or xp(p, "./w:pPr/w:sectPr | ./w:pPr/w:framePr | .//w:pPrChange | .//w:rPrChange | .//w:fldChar | .//w:instrText | .//w:txbxContent | .//w:object | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo"):
        return False
    if plain_text(p) and re.fullmatch(r"(?:Step\s+\d+\s+(?:completed|complete)|Schritt\s+\d+\s+abgeschlossen)[.!]?", text(p).strip(), re.I):
        return True
    if text(p).strip() or marker(p) is not None or xp(p, ".//w:t | .//w:sym | .//@r:* | .//wp:anchor | ./w:pPr/w:numPr | .//w:bookmarkStart | .//w:bookmarkEnd"):
        return False
    if any(c.tag not in {w_tag("pPr"), w_tag("r")} and not proof_marker(c) for c in p):
        return False
    if any(c.tag not in {w_tag("rPr"), w_tag("drawing"), f"{{{MC}}}AlternateContent"} for r in p.findall(w_tag("r")) for c in r):
        return False
    if len(xp(p, ".//w:drawing")) != 1 or len(xp(p, ".//wp:inline")) != 1:
        return False
    if xp(p, ".//a:graphicData/@uri") != [WPS] or xp(p, ".//a:prstGeom/@prst") != ["rect"]:
        return False
    # If a VML fallback exists, it must also be a rectangle, not arbitrary art.
    fallback = xp(p, ".//w:pict")
    if fallback and (len(fallback) != 1 or len(xp(p, ".//w:pict/v:rect")) != 1):
        return False
    extents = xp(p, ".//wp:inline/wp:extent")
    if len(extents) != 1:
        return False
    try:
        cx, cy = (int(extents[0].get(k, "0")) for k in ("cx", "cy"))
    except ValueError:
        return False
    # 0.4 inch maximum, square within 20%; excludes the wide red section bar.
    return 0 < min(cx, cy) <= max(cx, cy) <= 365760 and min(cx, cy) * 5 >= max(cx, cy) * 4




SMARTTAG_URI = "urn:schemas-microsoft-com:office:smarttags"


def smart_tag(node):
    """Recognize legacy Word semantic wrappers, not arbitrary nested content."""
    if (node.tag != w_tag("smartTag")
            or set(node.attrib) != {w_tag("uri"), w_tag("element")}
            or node.get(w_tag("uri")) != SMARTTAG_URI
            or not node.get(w_tag("element"))
            or (node.text or "").strip() or (node.tail or "").strip()):
        return False
    return bool(len(node)) and all(
        (c.tag == w_tag("r") and not (c.text or "").strip()
         and not (c.tail or "").strip()
         and all(q.tag in {w_tag("rPr"), w_tag("t")} for q in c))
        or proof_marker(c) or smart_tag(c) for c in node)


def semantic_runs(p):
    """Direct runs and verified smart-tag runs; preserve wrappers verbatim."""
    for c in p:
        if c.tag == w_tag("r"):
            yield c
        elif smart_tag(c):
            yield from c.iter(w_tag("r"))


def tab_tail_spacer(p):
    """Recognize a non-list paragraph consisting only of layout tabs.

    Authorization to remove is restricted to a verified section tail.
    Tabs in text, fields, lists, or anchored/bookmarked content are retained.
    """
    if p is None or p.tag != w_tag("p") or (p.text or "").strip():
        return False
    if xp(p, "./w:pPr/w:pStyle | ./w:pPr/w:numPr | ./w:pPr/w:sectPr | ./w:pPr/w:framePr"):
        return False
    if any((c.tail or "").strip() for c in p.iter()):
        return False
    runs = p.findall(w_tag("r"))
    return (bool(runs) and all((c.tag == w_tag("pPr") and formatting_only(c))
            or c.tag == w_tag("r") for c in p)
            and all((c.tag == w_tag("rPr") and formatting_only(c))
                    or (c.tag == w_tag("tab") and not len(c) and not c.attrib
                        and not (c.text or "").strip()) for r in runs for c in r)
            and bool(xp(p, "./w:r/w:tab")))


def verified_completion_anchor(a):
    """Only the observed paragraph-relative, unwrapped square variant.

    Use its geometry for recognition, never mutate the actual drawing.
    """
    if (a.get("simplePos") != "0" or a.get("behindDoc") != "0"
            or xp(a, "./wp:positionH/@relativeFrom") != ["column"]
            or xp(a, "./wp:positionV/@relativeFrom") != ["paragraph"]
            or len(xp(a, "./wp:wrapNone")) != 1
            or len(xp(a, "./wp:positionH/wp:posOffset")) != 1
            or len(xp(a, "./wp:positionV/wp:posOffset")) != 1):
        return False
    try:
        h = int(xp(a, "./wp:positionH/wp:posOffset/text()")[0])
        v = int(xp(a, "./wp:positionV/wp:posOffset/text()")[0])
    except (ValueError, IndexError):
        return False
    if not (0 <= h <= 9144000 and 0 <= v <= 365760):
        return False
    for c in a:
        if etree.QName(c).localname.startswith("wrap") and c.tag != "{" + NS["wp"] + "}wrapNone":
            return False
        if etree.QName(c).localname in {"sizeRelH", "sizeRelV"}:
            if len(c) != 1 or (c[0].text or "").strip() != "0":
                return False
    return True


def completion_marker(p):
    """Extend the original strict predicate to two verified layout variants."""
    if _original_completion_marker(p):
        return True
    if p is None or p.tag != w_tag("p"):
        return False
    from copy import deepcopy
    clone = deepcopy(p)
    # Only pure tab runs *before* the drawing can be ignored for recognition.
    # Do not remove them from the source paragraph.
    runs = clone.findall(w_tag("r"))
    for r in runs[:-1]:
        if (r.findall(w_tag("tab")) and all((q.tag == w_tag("rPr") and formatting_only(q))
                or (q.tag == w_tag("tab") and not q.attrib and not len(q)
                    and not (q.text or "").strip()) for q in r)
                and not any((q.tail or "").strip() for q in r.iter())):
            clone.remove(r)
    anchors = xp(clone, ".//wp:anchor")
    if anchors:
        if len(anchors) != 1 or not verified_completion_anchor(anchors[0]):
            return False
        anchors[0].tag = "{" + NS["wp"] + "}inline"
    # Same geometry, relationship, content, fallback and revision checks as before.
    return _original_completion_marker(clone)


def bounded_inline_height(p):
    """Return inline drawing height in EMUs; None means unsafe to group."""
    if xp(p, ".//wp:anchor | .//w:object | .//w:txbxContent | .//w:br[@w:type='page']"):
        return None
    drawings = xp(p, ".//w:drawing")
    extents = xp(p, ".//wp:inline/wp:extent")
    if len(drawings) != len(extents):
        return None
    try:
        heights = [int(n.get("cy", "0")) for n in extents]
    except ValueError:
        return None
    if any(h <= 0 for h in heights):
        return None
    return sum(heights)


def groupable_tail(p, headings):
    if (p is None or p.tag != w_tag("p") or p in headings
            or any(s.startswith(("Heading", "TOC", "Title")) for s in style(p))
            or marker(p) is not None or completion_marker(p)
            or xp(p, "./w:pPr/w:sectPr | ./w:pPr/w:framePr | ./w:pPr/w:pageBreakBefore[not(@w:val='0' or @w:val='false' or @w:val='off')] | .//w:fldChar | .//w:instrText | .//w:fldSimple | .//w:sdt | .//w:pPrChange | .//w:rPrChange | .//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo")):
        return False
    return (bool(instructional_runs(p)) or (not text(p).strip() and bool(xp(p, ".//wp:inline")))) and bounded_inline_height(p) is not None


def extend_closing_group(previous, headings):
    """Keep a short list answer or exit instruction with its nearby context.

    At most three substantive paragraphs (plus the marker), 480 characters,
    and 2.25 inches of inline drawings. Never jump over unrelated content.
    This is a bounded flow heuristic, not a page-fit guarantee.
    """
    if not groupable_tail(previous, headings) or len(text(previous)) > 180:
        return 0
    height = bounded_inline_height(previous)
    length = len(text(previous))
    group = [previous]
    candidate = previous.getprevious()
    while len(group) < 3 and groupable_tail(candidate, headings):
        next_height = bounded_inline_height(candidate)
        next_length = len(text(candidate))
        if height + next_height > 2057400 or length + next_length > 480:
            break
        # A list value needs its instruction or preceding list context. For
        # prose, include one preceding screenshot or short closing instruction.
        if len(group) > 1 and next_height == 0 and not xp(group[-1], "./w:pPr/w:numPr"):
            break
        # Do not extend a chain already linked from an earlier paragraph.
        earlier = candidate.getprevious()
        if earlier is not None and xp(earlier, "./w:pPr/w:keepNext[not(@w:val='0' or @w:val='false' or @w:val='off')]"):
            break
        group.append(candidate)
        height += next_height
        length += next_length
        candidate = earlier
    for p in group[1:]:
        set_value(properties(p), "keepNext", "1")
        set_value(properties(p), "keepLines", "1")
    return len(group) - 1


def figure_spacer(p):
    # The corpus also contains empty underlined paragraph marks. Underline
    # styling alone carries no text or objects. Restrict this extra allowance
    # to the gap between a verified figure and its explicit caption.
    if empty_spacer(p):
        return True
    if p.tag != w_tag("p") or len(p) != 1 or p[0].tag != w_tag("pPr"):
        return False
    pp = p[0]
    if not xp(pp, "./w:rPr/w:u") or (p.text or "").strip():
        return False
    return all((etree.QName(c).namespace == NS["w"] and etree.QName(c).localname in SAFE_FORMAT)
               or (c.tag == w_tag("u") and c.getparent().tag == w_tag("rPr") and not len(c))
               for c in pp.iter()) and not any((c.text or "").strip() or (c.tail or "").strip() for c in pp.iter())


def group_figure_captions(body):
    """Associate an explicit figure label (and its same-list caption) with
    the preceding inline figure. No changes to fields, list IDs, or drawings.
    """
    count = removed = 0
    for p in list(body):
        if (p.tag != w_tag("p") or not re.match(r"^(?:Figure|Abbildung)\s+\d+\b", text(p).strip(), re.I)
                or not groupable_tail(p, ()) or not plain_text(p)):
            continue
        figure = p.getprevious()
        spacers = []
        while figure is not None and figure_spacer(figure):
            spacers.append(figure)
            figure = figure.getprevious()
        if (figure is None or not groupable_tail(figure, ()) or text(figure).strip()
                or len(xp(figure, ".//wp:inline")) != 1
                or not (0 < bounded_inline_height(figure) <= 3657600)):
            continue
        captions = [p]
        ids = xp(p, "./w:pPr/w:numPr/w:numId/@w:val")
        q = p.getnext()
        while ids and q is not None and xp(q, "./w:pPr/w:numPr/w:numId/@w:val") == ids:
            if len(captions) >= 3 or not plain_text(q) or not groupable_tail(q, ()) or re.match(r"^(?:Figure|Abbildung)\s+\d+\b", text(q).strip(), re.I):
                captions = []
                break
            captions.append(q)
            q = q.getnext()
        if not captions or sum(len(text(c)) for c in captions) > 350:
            continue
        for spacer in spacers:
            body.remove(spacer)
            removed += 1
        for c in [figure, *captions[:-1]]:
            set_value(properties(c), "keepNext", "1")
        for c in captions:
            set_value(properties(c), "keepLines", "1")
        count += 1
    return count, removed


def normalize_cover_dates(body, first_heading, profile):
    """Normalize standalone month/year cover metadata without changing dates."""
    count = 0
    for p in list(body)[:body.index(first_heading)]:
        if (p.tag == w_tag("p") and not style(p) and plain_text(p)
                and not xp(p, "./w:pPr/w:numPr | ./w:pPr/w:framePr")
                and re.fullmatch(r"(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}", text(p).strip(), re.I)):
            format_runs(p, profile["fonts"], profile["sizes"])
            count += 1
    return count


def group_completion_markers(body, headings):
    """Keep a verified section-tail marker with the last substantive paragraph."""
    counts = Counter(presentation_completion_markers_grouped=0,
                     presentation_completion_breaks_removed=0,
                     presentation_completion_spacers_removed=0,
                     presentation_completion_candidates_review=0,
                     presentation_closing_context_grouped=0)
    headings = tuple(headings)
    for i, heading in enumerate(headings):
        if heading.getparent() is not body:
            continue
        end = headings[i + 1] if i + 1 < len(headings) else None
        if end is not None:
            boundary = end.getprevious()
            if marker(boundary) is not None:
                end = boundary
        stop = body.index(end) if end is not None else len(body)
        start = body.index(heading) + 1
        tail = list(body)[start:stop]
        if tail and tail[-1].tag == w_tag("sectPr"):
            tail.pop()
        # Do not scan across TOC controls, foreign sections, or arbitrary content.
        trailing = []
        while tail and (empty_spacer(tail[-1]) or standalone_break(tail[-1]) or tab_tail_spacer(tail[-1])):
            trailing.append(tail.pop())
        if not tail:
            continue
        candidate = tail.pop()
        if not completion_marker(candidate):
            if candidate.tag == w_tag("p") and not text(candidate).strip() and xp(candidate, ".//w:drawing | .//w:pict"):
                counts["presentation_completion_candidates_review"] += 1
            continue
        between = []
        while tail and (empty_spacer(tail[-1]) or standalone_break(tail[-1])):
            between.append(tail.pop())
        if not tail:
            continue
        previous = tail[-1]
        if (previous.tag != w_tag("p") or previous in headings
                or any(s.startswith(("Heading", "TOC")) for s in style(previous))
                or marker(previous) is not None or completion_marker(previous)
                or xp(previous, "./w:pPr/w:sectPr | ./w:pPr/w:framePr | .//w:pPrChange | .//w:rPrChange | .//w:fldChar | .//w:instrText | .//w:txbxContent | .//w:object | .//w:ins | .//w:del")
                or not (text(previous).strip() or xp(previous, ".//wp:inline"))):
            counts["presentation_completion_candidates_review"] += 1
            continue
        # Retain the existing shape/text and previous instructional payload.
        for spacer in between + trailing:
            counts["presentation_completion_breaks_removed"] += len(xp(spacer, ".//w:br[@w:type='page']"))
            counts["presentation_completion_spacers_removed"] += int(empty_spacer(spacer) or tab_tail_spacer(spacer))
            body.remove(spacer)
        pp = properties(candidate)
        set_value(pp, "pageBreakBefore", "0")
        set_value(pp, "keepNext", "0")
        set_value(pp, "keepLines", "1")
        set_value(properties(previous), "keepNext", "1")
        counts["presentation_completion_markers_grouped"] += 1
        counts["presentation_closing_context_grouped"] += extend_closing_group(previous, headings)
    return counts


def refine_cover_logo(p, *, keep_previous=False):
    """Use in-flow left alignment and consistent spacing; never pin to a page."""
    pp = properties(p)
    set_value(pp, "jc", "left")
    set_value(pp, "keepLines", "1")
    set_value(pp, "keepNext", "0")
    spacing = pp.find(w_tag("spacing"))
    attrs = dict(spacing.attrib) if spacing is not None else {}
    for key in ("beforeAutospacing", "afterAutospacing", "beforeLines", "afterLines"):
        attrs.pop(w_tag(key), None)
    attrs.update({w_tag("before"): "120", w_tag("after"): "0"})
    prop(pp, "spacing", attrs)
    if keep_previous:
        previous = p.getprevious()
        if (previous is not None and plain_text(previous)
                and not xp(previous, "./w:pPr/w:numPr | ./w:pPr/w:framePr")
                and not any(s.startswith(("Heading", "TOC")) for s in style(previous))):
            set_value(properties(previous), "keepNext", "1")


def normalize_presentation(root, destination_styles, reference_styles, headings, generated_ids, cover_logos=()):
    body = root.find(w_tag("body"))
    if body is None or xp(body, ".//w:tbl"):
        raise ValueError("Presentation formatting requires a table-free body.")
    headings = tuple(p for p in headings if p.getparent() is body and style(p) == ["Heading2"])
    if not headings:
        return {}
    fonts, profiles, after = heading_profile(reference_styles, destination_styles)
    profile = reference_profile(reference_styles)
    counts = Counter(presentation_boundaries_normalized=0, presentation_breaks_removed=0,
                     presentation_spacers_removed=0, presentation_headings_formatted=0,
                     presentation_times_aligned=0, presentation_list_items_grouped=0,
                     presentation_cover_spacers_removed=0, presentation_body_logos_aligned=0,
                     presentation_cover_logos_repositioned=0, presentation_toc_boundaries_created=0,
                     presentation_cover_text_formatted=0)
    # Cover layout whitespace is not content. Remove only known formatting-only
    # empty paragraphs preceding the first verified heading, never a field or image.
    first = body.index(headings[0])
    for p in list(body)[:first]:
        if empty_spacer(p):
            body.remove(p)
            counts["presentation_cover_spacers_removed"] += 1
        elif (p.tag == w_tag("p") and not text(p)
              and len(xp(p, ".//wp:inline/wp:docPr")) == 1
              and not xp(p, ".//wp:anchor | .//w:fldChar | .//w:instrText | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:pict")
              and (xp(p, ".//wp:docPr/@descr") == ["SAP_UniversityAlliances_scrn_R_pos_stac3"]
                   or (xp(p, ".//wp:docPr/@name") == ["Bild 3"] and xp(p, ".//*[local-name()='decorative']/@val") and not xp(p, ".//wp:docPr/@descr")))):
            # Align an identified logo in place. Do not relocate it or rewrite
            # footer parts, which would require a new preservation authorization.
            refine_cover_logo(p)
            counts["presentation_body_logos_aligned"] += 1
    # Reference typography for text-only introductory paragraphs; do not
    # resize pictures, replace styles globally or change emphasis in prose.
    for p in list(body)[:body.index(headings[0])]:
        if (style(p) in (["Text1Cover"], ["Text2Cover"], ["Heading2Cover"])
                and plain_text(p) and not xp(p, "./w:pPr/w:numPr")):
            format_runs(p, profile["fonts"], profile["sizes"])
            pp = properties(p)
            # Retain source alignment and indentation, use reference spacing.
            spacing = dict(profile["spacing"])
            # Compact cover spacing rather than shrinking readable type to
            # force a long cover onto a fixed-size first page.
            spacing.update({w_tag("before"): "0", w_tag("after"): "60", w_tag("line"): "240", w_tag("lineRule"): "auto"})
            prop(pp, "spacing", spacing)
            if style(p) == ["Heading2Cover"]:
                set_value(pp, "keepNext", "1")
                set_value(pp, "keepLines", "1")
            counts["presentation_cover_text_formatted"] += 1
    for p in list(body)[:body.index(headings[0])]:
        if list_identity(p, {str(i) for i in generated_ids}) is not None and small_list_item(p):
            prop(properties(p), "spacing", {w_tag("before"): "0", w_tag("after"): "0", w_tag("line"): "240", w_tag("lineRule"): "auto"})
    for h in headings:
        boundary, removed_breaks, removed_spacers = normalize_boundary(body, h)
        counts["presentation_boundaries_normalized"] += boundary
        counts["presentation_breaks_removed"] += removed_breaks
        counts["presentation_spacers_removed"] += removed_spacers
        counts["presentation_headings_formatted"] += format_heading(h, dict(fonts.attrib), profiles["Heading2"])
        # Time metadata must occur near its verified heading, before arbitrary
        # instructional narrative. Overview employee lists can be longer.
        cursor = h.getnext()
        for _ in range(22):
            if cursor is None or cursor.tag != w_tag("p") or style(cursor) == ["Heading2"]:
                break
            if re.fullmatch(r"Time\s+\d+\s+min", text(cursor), re.I) and plain_text(cursor) and not xp(cursor, "./w:pPr/w:numPr | ./w:pPr/w:framePr"):
                pp = properties(cursor)
                for name in ("tabs", "ind"):
                    for old in pp.findall(w_tag(name)):
                        pp.remove(old)
                prop(pp, "spacing", {w_tag("before"): "0", w_tag("after"): after})
                set_value(pp, "jc", "left")
                format_runs(cursor, profile["fonts"], profile["sizes"])
                counts["presentation_times_aligned"] += 1
                # Trim only immediately following formatting-only spacers,
                # never a page break, drawing, field, or existing list item.
                following = cursor.getnext()
                while following is not None and empty_spacer(following):
                    after_spacer = following.getnext()
                    body.remove(following)
                    counts["presentation_spacers_removed"] += 1
                    following = after_spacer
                break
            cursor = cursor.getnext()
    # The known MM logo is decorative and belongs after the cover Notes in
    # the reference structure. Move only the verified plan's actual picture.
    for logo in cover_logos:
        if logo.getparent() is not body or body.index(logo) >= body.index(headings[0]):
            raise ValueError("Unexpected verified cover picture position.")
        section_marker = headings[0].getprevious()
        if marker(section_marker) is None:
            raise ValueError("Missing section marker after verified cover picture.")
        body.remove(logo)
        body.insert(body.index(section_marker), logo)
        # Keep the last Notes paragraph with its logo to avoid an isolated
        # logo page when Word must flow a long cover onto another page.
        previous = logo.getprevious()
        if previous is not None and plain_text(previous):
            set_value(properties(previous), "keepNext", "1")
        refine_cover_logo(logo, keep_previous=True)
        counts["presentation_cover_logos_repositioned"] += 1
    counts["presentation_list_items_grouped"] = group_lists(body, {str(i) for i in generated_ids}, profile)
    counts["presentation_instructional_paragraphs_formatted"] = normalize_instructional_body(body, headings[0], profile)
    completion_counts = group_completion_markers(body, headings)
    counts.update(completion_counts)
    counts["presentation_breaks_removed"] += completion_counts["presentation_completion_breaks_removed"]
    counts["presentation_spacers_removed"] += completion_counts["presentation_completion_spacers_removed"]
    captions, caption_spacers = group_figure_captions(body)
    counts["presentation_figure_groups"] = captions
    counts["presentation_caption_spacers_removed"] = caption_spacers
    counts["presentation_spacers_removed"] += caption_spacers
    counts["presentation_cover_dates_formatted"] = normalize_cover_dates(body, headings[0], profile)
    counts["presentation_toc_boundaries_created"] = place_toc(body)
    counts["presentation_hard_breaks_remaining"] = len(xp(body, ".//w:br[@w:type='page']"))
    return dict(counts)
