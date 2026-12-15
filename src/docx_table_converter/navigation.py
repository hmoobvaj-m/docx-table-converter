"""Repair the verified stale PP TOC cache from real, bookmarked headings."""

import re
from copy import deepcopy
from collections import Counter

from .constants import NS, w_tag
from .remaining_layouts import heading, text, xp, only


def cache_entry(p, *, first=False):
    """Accept only a generated entry with a single PAGEREF and cached page."""
    links = p.findall(w_tag("hyperlink"))
    if len(links) != 1 or not only(p, "pPr r hyperlink" if first else "pPr hyperlink"):
        return None
    link = links[0]
    anchor = link.get(w_tag("anchor"))
    if (not re.fullmatch(r"_Toc\d+", anchor or "") or not only(link, "r")
            or not all(only(r, "rPr t tab fldChar instrText") for r in link)):
        return None
    if xp(link, ".//w:fldChar/@w:fldCharType") != ["begin", "separate", "end"]:
        return None
    codes = xp(link, ".//w:instrText/text()")
    if len(codes) != 1 or codes[0].strip() != f"PAGEREF {anchor} \\h":
        return None
    tabs = xp(link, "./w:r/w:tab")
    if len(tabs) != 1:
        return None
    runs = list(link)
    index = runs.index(tabs[0].getparent())
    if index == 0 or not all(only(r, "rPr t") and r.find(w_tag("t")) is not None for r in runs[:index]):
        return None
    suffix = [c for r in runs[index:] for c in r if c.tag != w_tag("rPr")]
    if [c.tag for c in suffix] != [w_tag(n) for n in ("tab", "fldChar", "instrText", "fldChar", "t", "fldChar")]:
        return None
    pages = xp(link, "./w:r/w:t/text()")
    if not pages or not (pages[-1].strip().isdigit() or pages[-1].strip() == "?"):
        return None
    return anchor, link, index, pages[-1]


def repair_pp_cache(body):
    """Rebuild only the observed stale PP generated TOC, never body content.

    Source precondition: all real headings have a unique existing TOC bookmark,
    one formatting-only empty step wrapper, and the known one-stale/one-duplicate
    cache pattern. No destination is invented and no source bookmark is added.
    Returns 0 for other documents. Word must recalculate all page numbers.
    """
    tables = body.findall(w_tag("tbl"))
    if not tables:
        return 0
    h = heading(tables[-1])
    if h is None or text(h) != "PP Challenge":
        return 0
    from .remaining_layouts import classify_extended
    if sum(classify_extended(t) == "SAP_EMPTY_HEADING_LAYOUT" for t in tables) != 1:
        return 0
    headings = [p for t in tables if (p := heading(t)) is not None and text(p)]
    if len(headings) != 17 or text(headings[0]) != "Process Overview" or any(
        not re.fullmatch(rf"Step\s+{i}\s*:\s*.+", text(p)) for i, p in enumerate(headings[1:-1], 1)
    ):
        raise ValueError("PP TOC repair requires the complete sequential source heading set.")
    all_names = Counter(xp(body, ".//w:bookmarkStart/@w:name"))
    anchors = []
    for p in headings:
        names = [n for n in xp(p, ".//w:bookmarkStart/@w:name") if re.fullmatch(r"_Toc\d+", n)]
        if len(names) != 1 or all_names[names[0]] != 1:
            raise ValueError("PP TOC repair has an ambiguous destination.")
        anchors.append(names[0])
    if len(set(anchors)) != len(anchors):
        raise ValueError("PP TOC repair has duplicate destination bookmarks.")
    entries = xp(body, ".//w:p[w:pPr/w:pStyle[@w:val='TOC1']]")
    if len(entries) != len(headings):
        raise ValueError("Unexpected PP TOC entry count.")
    parent = entries[0].getparent()
    start = parent.index(entries[0])
    if list(parent)[start:start + len(entries)] != entries:
        raise ValueError("PP TOC entries are not contiguous.")
    parts = [cache_entry(p, first=i == 0) for i, p in enumerate(entries)]
    if any(part is None for part in parts):
        raise ValueError("PP TOC includes unsupported generated content.")
    old_anchors = [part[0] for part in parts]
    if old_anchors == anchors:
        return 0
    stale = set(old_anchors) - set(anchors)
    missing = set(anchors) - set(old_anchors)
    duplicates = [a for a, n in Counter(old_anchors).items() if n > 1]
    if (len(stale) != 1 or len(missing) != 2 or len(duplicates) != 1
            or Counter(old_anchors)[duplicates[0]] != 2 or any(a in all_names for a in stale)
            or old_anchors[0] != anchors[0] or old_anchors[-1] != anchors[-1]):
        raise ValueError("Unrecognized PP TOC inconsistency; manual review required.")
    # Require one native TOC begin/separate in first entry and a standalone end.
    first = entries[0]
    if (xp(first, "./w:r/w:fldChar/@w:fldCharType") != ["begin", "separate"]
            or [s.strip() for s in xp(first, "./w:r/w:instrText/text()")] != [r'TOC \o "1-3" \h \z \u']):
        raise ValueError("Unrecognized PP outer TOC field.")
    end = entries[-1].getnext()
    if end is None or xp(end, ".//w:fldChar/@w:fldCharType") != ["end"] or text(end):
        raise ValueError("Unrecognized PP TOC closing field.")
    pages = {part[0]: part[3] for part in parts}
    # Use a clean copy of the regular entry's formatting and field structure.
    # Existing page numbers are cache only; new entries get an honest unknown.
    template = entries[1]
    for index, (p, target, source_heading) in enumerate(zip(entries, anchors, headings)):
        if index == 0:
            continue
        replacement = deepcopy(template)
        for attr in list(replacement.attrib):
            if attr.endswith("}paraId") or attr.endswith("}textId"):
                replacement.attrib.pop(attr)
        anchor, link, offset, _ = cache_entry(replacement)
        link.set(w_tag("anchor"), target)
        # Retain original generated field runs but replace heading display text.
        title_runs = list(link)[:offset]
        title = title_runs[0].find(w_tag("t"))
        title.text = text(source_heading)
        for run in title_runs[1:]:
            link.remove(run)
        xp(link, ".//w:instrText")[0].text = f" PAGEREF {target} \\h "
        xp(link, ".//w:t")[-1].text = pages.get(target, "?")
        parent.replace(p, replacement)
    return len(entries)


def normalize_verified_headings(body, headings):
    """Complete semantic heading mapping for headings from verified table plans.

    The established visual formatter may conservatively skip direct formatting
    variants. Preserve their formatting but enforce the semantic outline level.
    """
    if not headings:
        return 0
    count = 0
    for p in headings:
        if p.getparent() is not body:
            raise ValueError("Verified section heading was not moved to the body.")
        props = p.find(w_tag("pPr"))
        node = props.find(w_tag("pStyle"))
        if node.get(w_tag("val")) == "Heading2":
            continue
        if (node.get(w_tag("val")) != "Heading1" or not text(p)
                or not only(p, "pPr r bookmarkStart bookmarkEnd")
                or not all(only(r, "rPr t") for r in p.findall(w_tag("r")))
                or xp(p, ".//w:numPr | .//w:sectPr | .//w:pPrChange | .//w:rPrChange")):
            raise ValueError("Unsupported verified heading markup.")
        outline = props.find(w_tag("outlineLvl"))
        if outline is not None:
            outline.set(w_tag("val"), "1")
        node.set(w_tag("val"), "Heading2")
        count += 1
    # Empty source Heading1 paragraphs are layout artifacts, not sections.
    from .remaining_layouts import blank
    for p in body.findall(w_tag("p")):
        if blank(p) and xp(p, "./w:pPr/w:pStyle/@w:val") == ["Heading1"]:
            p.find(w_tag("pPr")).remove(p.find(f"{w_tag('pPr')}/{w_tag('pStyle')}"))
    return count
