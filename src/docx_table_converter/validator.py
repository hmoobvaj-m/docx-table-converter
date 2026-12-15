"""Read-only preservation and structural checks for converter output."""

import argparse
import json
import posixpath
import re
from collections import Counter
from copy import deepcopy
from pathlib import Path
from zipfile import BadZipFile

from lxml import etree

from .constants import DOCUMENT_PART, NUMBERING_PART, NS, w_tag
from .package import DocxPackage
from .classifier import classify_table
from .cover_picture import plan_cover_picture
from .cover_layout import cover_shape_pair, spacer
from .mixed_overview import mixed_overview_plan
from .remaining_layouts import nested_group, add_record_labels, text as layout_text, STORY_HEADINGS
from .navigation import repair_pp_cache
from .presentation import projected_cover_logo, project_toc_heading
from . import final_presentation as final


STYLES = "word/styles.xml"
RELS = "word/_rels/document.xml.rels"

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
DECOR = "{http://schemas.microsoft.com/office/drawing/2017/decorative}decorative"

OLD_TOC = r'TOC \o "1-3" \h \z \u'
NEW_TOC = r'TOC \o "2-2" \h \z'


def xp(node, expression):
    return node.xpath(
        expression,
        namespaces={**NS, "mc": MC},
    )


def sig(node):
    """Compare meaningful XML independently of prefix serialization."""

    return (
        node.tag,
        tuple(sorted(node.attrib.items())),
        (
            node.text
            if not len(node) or (node.text or "").strip()
            else None
        ),
        tuple(sig(child) for child in node),
    )


def normalized_text(value):
    return " ".join((value or "").split())


def inside(node, wrappers):
    return any(
        parent in wrappers
        for parent in node.iterancestors()
    )


def cover_wrappers(body):
    """Authorize only the verified leading cover wrapper pair.

    Recognition is shared; preservation comparisons remain independent.
    """

    candidates = []

    known_names = {
        "Rectangle 2",
        "Rectangle 3",
        "Rectangle 7",
        "Rectangle 8",
    }

    for p in body:
        if spacer(p):
            continue

        if p.tag != w_tag("p"):
            break

        names = xp(
            p,
            "./w:r/mc:AlternateContent/mc:Choice/"
            "w:drawing/wp:anchor/wp:docPr/@name",
        )

        if not any(
            name in known_names
            for name in names
        ):
            break

        candidates.append(p)

    if not candidates:
        return set()

    cover_shape_pair(candidates)

    return {
        wrapper
        for p in candidates
        for wrapper in xp(
            p,
            "./w:r/mc:AlternateContent",
        )
    }


def expected_cover_pictures(body):
    """Compute authorized picture replacements from the original source."""

    table = body.find(w_tag("tbl"))

    if (
        table is None
        or classify_table(table)["kind"] != "SAP_COVER_PAGE"
    ):
        return {}

    picture = plan_cover_picture(table)

    return (
        {picture.anchor: picture.inline}
        if picture is not None
        else {}
    )


def expected_overview_pictures(body):
    """Authorize only pictures in verified mixed Overview tables."""

    replacements = {}

    for table in body.findall(w_tag("tbl")):
        plan = mixed_overview_plan(table)

        if plan is not None and plan.anchor is not None:
            replacements[plan.anchor] = plan.inline

    return replacements


def reading_sequence(body, cover, replacements=None):
    """Compare the relative order of text and embedded objects."""

    replacements = replacements or {}

    result = []

    for node in xp(
        body,
        ".//w:t | .//wp:inline | .//wp:anchor | "
        ".//w:pict | .//w:sym",
    ):
        if node.tag == w_tag("t"):
            if inside(node, cover) and xp(
                node, "ancestor::mc:Fallback"
            ):
                continue

            value = normalized_text(node.text)

            if value:
                result.append(("text", value))

        elif not inside(node, cover):
            result.append((
                "object",
                sig(replacements.get(node, node)),
            ))

    return result


def text_sequence(body, cover):
    values = []

    for node in xp(body, ".//w:t"):
        if inside(node, cover) and xp(
            node, "ancestor::mc:Fallback"
        ):
            continue

        value = normalized_text(node.text)

        if value:
            values.append(value)

    return values


def elements(body, expression, excluded=(), replacements=None):
    replacements = replacements or {}

    return [
        sig(replacements.get(node, node))
        for node in xp(body, expression)
        if not inside(node, excluded)
    ]


def additions_only(old, new, allowed):
    """Permit new definitions while preserving existing ones."""

    if old.tag != new.tag or old.attrib != new.attrib:
        return False

    expected = iter(map(sig, old))
    current = next(expected, None)

    for child in new:
        if sig(child) == current:
            current = next(expected, None)

        elif child.tag not in allowed:
            return False

    return current is None


def unique_index(nodes, attribute):
    values = [
        node.get(attribute)
        for node in nodes
    ]

    if (
        None in values
        or len(values) != len(set(values))
    ):
        return None

    return dict(zip(values, nodes))


def valid_lists(body, numbering):
    nums = unique_index(
        numbering.findall(w_tag("num")),
        w_tag("numId"),
    )

    abstracts = unique_index(
        numbering.findall(w_tag("abstractNum")),
        w_tag("abstractNumId"),
    )

    if nums is None or abstracts is None:
        return False

    for num in nums.values():
        refs = xp(num, "./w:abstractNumId/@w:val")

        if len(refs) != 1 or refs[0] not in abstracts:
            return False

    for props in xp(body, ".//w:pPr/w:numPr"):
        ids = xp(props, "./w:numId/@w:val")

        levels = (
            xp(props, "./w:ilvl/@w:val")
            or ["0"]
        )

        if len(ids) != 1 or len(levels) != 1:
            return False

        if ids == ["0"]:
            continue

        num = nums.get(ids[0])

        if num is None:
            return False

        abstract = abstracts[
            xp(num, "./w:abstractNumId/@w:val")[0]
        ]

        available = (
            xp(abstract, "./w:lvl/@w:ilvl")
            + xp(num, "./w:lvlOverride/w:lvl/@w:ilvl")
        )

        if levels[0] not in available:
            return False

    return True


def valid_bookmarks(body):
    starts = xp(body, ".//w:bookmarkStart/@w:id")
    ends = xp(body, ".//w:bookmarkEnd/@w:id")
    names = xp(body, ".//w:bookmarkStart/@w:name")

    return (
        len(starts) == len(set(starts)) == len(names)
        and Counter(starts) == Counter(ends)
        and all(
            anchor in names
            for anchor in xp(
                body, ".//w:hyperlink/@w:anchor"
            )
        )
    )


def native_list_signatures(body, original_ids):
    """Verify original paragraph-to-list membership and hierarchy, not just IDs."""
    return [(layout_text(p), sig(props)) for p in xp(body, ".//w:p[w:pPr/w:numPr]")
            for props in p.findall(f"{w_tag('pPr')}/{w_tag('numPr')}")
            if xp(props, "./w:numId/@w:val") and xp(props, "./w:numId/@w:val")[0] in original_ids]


def record_lists_valid(body, groups, numbering, original_ids):
    """Every source-derived record must be a decimal category with bullet values."""
    paragraphs = body.findall(w_tag("p"))
    nums = unique_index(numbering.findall(w_tag("num")), w_tag("numId"))
    abstracts = unique_index(numbering.findall(w_tag("abstractNum")), w_tag("abstractNumId"))
    if nums is None or abstracts is None:
        return False
    used = set(original_ids)
    cursor = 0
    for group in groups:
        expected = [(layout_text(p), str(int(i != 0))) for record in group.records for i, p in enumerate(record)]
        matches = []
        for start in range(cursor, len(paragraphs) - len(expected) + 1):
            window = paragraphs[start:start + len(expected)]
            actual = [(layout_text(p), (xp(p, "./w:pPr/w:numPr/w:ilvl/@w:val") or ["0"])[0]) for p in window]
            if actual == expected:
                matches.append((start, window))
        if len(matches) != 1:
            return False
        start, window = matches[0]
        ids = [xp(p, "./w:pPr/w:numPr/w:numId/@w:val") for p in window]
        if not ids or len(ids[0]) != 1 or any(i != ids[0] for i in ids):
            return False
        num_id = ids[0][0]
        if num_id in used or num_id not in nums:
            return False
        refs = xp(nums[num_id], "./w:abstractNumId/@w:val")
        if len(refs) != 1 or refs[0] not in abstracts:
            return False
        abstract = abstracts[refs[0]]
        if (xp(abstract, "./w:lvl[@w:ilvl='0']/w:numFmt/@w:val") != ["decimal"]
                or xp(abstract, "./w:lvl[@w:ilvl='1']/w:numFmt/@w:val") != ["bullet"]):
            return False
        used.add(num_id)
        cursor = start + len(window)
    return True


def pageref_targets_valid(body):
    """Validate complex and simple PAGEREF destinations, including split codes."""
    names = set(xp(body, ".//w:bookmarkStart/@w:name"))
    stack, codes = [], list(xp(body, ".//w:fldSimple/@w:instr"))
    for node in xp(body, ".//w:fldChar | .//w:instrText"):
        if node.tag == w_tag("instrText"):
            if stack:
                stack[-1].append(node.text or "")
        else:
            kind = node.get(w_tag("fldCharType"))
            if kind == "begin":
                stack.append([])
            elif kind == "end" and stack:
                codes.append("".join(stack.pop()))
    for code in codes:
        if re.match(r"^\s*PAGEREF\b", code, re.I):
            match = re.match(r'^\s*PAGEREF\s+(?:"([^"]+)"|(\S+))', code, re.I)
            if match is None or (match.group(1) or match.group(2)) not in names:
                return False
    return True


def valid_relationships(package, body):
    refs = set(
        xp(
            body,
            ".//@r:embed | .//@r:link | .//@r:id",
        )
    )

    if not refs:
        return True

    if RELS not in package.parts:
        return False

    relations = unique_index(
        package.xml(RELS).findall(
            f"{{{REL_NS}}}Relationship"
        ),
        "Id",
    )

    if relations is None or not refs <= relations.keys():
        return False

    for key in refs:
        relation = relations[key]
        target = relation.get("Target")

        if not target:
            return False

        if relation.get("TargetMode") != "External":
            path = (
                target.lstrip("/")
                if target.startswith("/")
                else posixpath.normpath(
                    posixpath.join("word", target)
                )
            )

            if path not in package.parts:
                return False

    return True


def toc_field(body):
    """Inspect complex field boundaries without using the converter."""

    stack, tocs = [], []

    for node in xp(
        body,
        ".//w:fldChar | .//w:instrText | .//w:hyperlink",
    ):
        if node.tag == w_tag("fldChar"):
            kind = node.get(w_tag("fldCharType"))

            if kind == "begin":
                stack.append({
                    "begin": node,
                    "code": [],
                    "links": [],
                    "separate": False,
                })

            elif (
                kind == "separate"
                and stack
                and not stack[-1]["separate"]
            ):
                stack[-1]["separate"] = True

            elif kind == "end" and stack:
                field = stack.pop()

                code = "".join(
                    n.text or ""
                    for n in field["code"]
                ).strip()

                if code.split()[:1] == ["TOC"]:
                    tocs.append(field)

            else:
                raise ValueError(
                    "Invalid complex field boundaries."
                )

        elif node.tag == w_tag("instrText"):
            if not stack or stack[-1]["separate"]:
                raise ValueError(
                    "Invalid field instruction position."
                )

            stack[-1]["code"].append(node)

        elif stack and stack[-1]["separate"]:
            stack[-1]["links"].append(
                node.get(w_tag("anchor"))
            )

    if stack:
        raise ValueError("Unclosed complex field.")

    return tocs


def field_stream(body, toc=None):
    """Ignore only the authorized TOC instruction and dirty flag."""

    stream = []

    for node in xp(
        body, ".//w:fldChar | .//w:instrText"
    ):
        tag, attrs, text, children = sig(node)

        if toc is not None and node is toc["begin"]:
            attrs = tuple(
                (k, v)
                for k, v in attrs
                if k != w_tag("dirty")
            )

        if (
            toc is not None
            and len(toc["code"]) == 1
            and node is toc["code"][0]
        ):
            text = NEW_TOC

            attrs = tuple(
                (k, v)
                for k, v in attrs
                if k != (
                    "{http://www.w3.org/XML/1998/namespace}space"
                )
            )

        stream.append(
            (tag, attrs, text, children)
        )

    return stream


def toc_control_signatures(tocs, authorized_toc=None):
    """Preserve native TOC controls, ignoring only authorized field edits."""

    controls = []
    seen = set()

    for toc in tocs:
        control = next(toc["begin"].iterancestors(w_tag("sdt")), None)

        if control is None or control in seen:
            continue

        seen.add(control)
        projected = deepcopy(control)

        if authorized_toc is not None:
            mapping = dict(zip(control.iter(), projected.iter()))
            begin = mapping.get(authorized_toc["begin"])
            code = authorized_toc["code"]

            if begin is not None and len(code) == 1 and code[0] in mapping:
                begin.attrib.pop(w_tag("dirty"), None)
                instruction = mapping[code[0]]
                instruction.text = NEW_TOC
                instruction.attrib.pop(
                    "{http://www.w3.org/XML/1998/namespace}space", None
                )

        controls.append(sig(projected))

    return controls


def sap_toc_valid(body, styles, toc):
    titles = xp(
        body,
        "./w:p[w:pPr/w:pStyle[@w:val='Heading1']]",
    )

    headings = xp(
        body,
        "./w:p[w:pPr/w:pStyle[@w:val='Heading2']]",
    )

    if (
        len(titles) != 1
        or titles[0] is not body[0]
        or not headings
    ):
        return False

    if (
        not toc["separate"]
        or len(toc["code"]) != 1
        or toc["code"][0].text.strip() != NEW_TOC
    ):
        return False

    if (
        toc["begin"].get(w_tag("dirty"))
        not in ("1", "true", "on")
        or toc["begin"].get(w_tag("fldLock"), "0")
        not in ("0", "false", "off")
    ):
        return False

    if (
        len(toc["links"]) != len(headings)
        or len(set(toc["links"])) != len(headings)
    ):
        return False

    counts = Counter(
        xp(body, ".//w:bookmarkStart/@w:name")
    )

    for level, paragraphs in enumerate(
        (titles, headings)
    ):
        if xp(
            styles,
            f"./w:style[@w:styleId='Heading{level + 1}']"
            "/w:pPr/w:outlineLvl/@w:val",
        ) != [str(level)]:
            return False

        if any(
            xp(
                p, "./w:pPr/w:outlineLvl/@w:val"
            ) not in ([], [str(level)])
            for p in paragraphs
        ):
            return False

    return all(
        anchor
        and counts[anchor] == 1
        and anchor in xp(
            p, ".//w:bookmarkStart/@w:name"
        )
        for anchor, p in zip(
            toc["links"], headings
        )
    )


def alt_inventory(body):
    """Report missing-description candidates without generating alt text."""

    missing = []
    described = decorative = 0

    for node in xp(body, ".//wp:docPr"):
        if any(
            c.get("val") in ("1", "true")
            for c in node.iter(DECOR)
        ):
            decorative += 1

        elif (node.get("descr") or "").strip():
            described += 1

        else:
            missing.append({
                "type": "DrawingML",
                "id": node.get("id"),
                "name": node.get("name"),
            })

    for pict in xp(body, ".//w:pict"):
        if xp(
            pict,
            "ancestor::mc:Fallback/"
            "parent::mc:AlternateContent/"
            "mc:Choice//w:drawing",
        ):
            continue

        if any(
            (c.get("alt") or "").strip()
            for c in pict.iterdescendants()
        ):
            described += 1

        else:
            missing.append({
                "type": "VML",
                "location": (
                    pict.getroottree().getpath(pict)
                ),
            })

    return {
        "described": described,
        "declared_decorative": decorative,
        "missing_description_candidates": missing,
    }


def validate(
    source,
    converted,
    *,
    sap_cover=False,
    sap_toc=False,
    sap_overview=False,
    sap_records=False,
    sap_story=False,
    sap_presentation=False,
):
    checks = []

    def check(name, passed, detail=None):
        checks.append({
            "name": name,
            "status": "PASS" if passed else "FAIL",
            "detail": detail,
        })

    def review(name, detail):
        checks.append({
            "name": name,
            "status": "REVIEW",
            "detail": detail,
        })

    with (
        DocxPackage(source) as before,
        DocxPackage(converted) as after,
    ):
        old_root = before.xml(DOCUMENT_PART)
        old = old_root.find(w_tag("body"))

        new = after.xml(DOCUMENT_PART).find(
            w_tag("body")
        )

        if old is None or new is None:
            raise ValueError("Missing document body.")

        check(
            "ZIP integrity",
            before.archive.testzip() is None
            and after.archive.testzip() is None,
        )

        old_parts = set(before.parts)
        new_parts = set(after.parts)

        # Derive the exact authorized footer modifications from original source
        # structure, relationships, and image bytes, never the candidate.
        logo_count, expected_footer = (final.relocate_logo(old_root, final.package_parts(before), source=True)
                                       if sap_presentation and sap_cover else (0, {}))
        footer_ok = all(name in new_parts and final.same_xml(data, after.archive.read(name))
                        for name, data in expected_footer.items())
        if expected_footer:
            check("Verified first-page footer relocation", footer_ok, sorted(expected_footer))

        check(
            "Package part inventory",
            old_parts | set(expected_footer) == new_parts,
            {
                "added": sorted(new_parts - old_parts),
                "removed": sorted(old_parts - new_parts),
            },
        )

        mutable = {
            DOCUMENT_PART,
            STYLES,
            NUMBERING_PART,
        }

        unexpected = sorted(
            p
            for p in (old_parts & new_parts) - mutable
            if before.digest(p) != after.digest(p)
            and not (p in expected_footer and footer_ok)
        )

        check(
            "Unrelated package parts",
            not unexpected,
            unexpected,
        )

        check(
            "Media hashes",
            before.media_hashes() == after.media_hashes(),
            {
                "source": len(before.media_hashes()),
                "converted": len(after.media_hashes()),
            },
        )

        for part, tags in (
            (STYLES, {w_tag("style")}),
            (
                NUMBERING_PART,
                {
                    w_tag("abstractNum"),
                    w_tag("num"),
                },
            ),
        ):
            if part in old_parts and part in new_parts:
                expected = before.xml(part)
                if sap_presentation:
                    if part == STYLES and sap_toc:
                        final.toc_styles(old_root, expected, "Arial", "24")
                    elif part == NUMBERING_PART:
                        final.decimal_fonts(old_root, expected, "Arial")
                candidate = after.xml(part)
                preserved = additions_only(expected, candidate, tags)
                if sap_presentation:
                    # Reject replacement by duplicate IDs disguised as additions.
                    id_attrs = ({w_tag("style"): w_tag("styleId")} if part == STYLES else
                                {w_tag("abstractNum"): w_tag("abstractNumId"), w_tag("num"): w_tag("numId")})
                    preserved = preserved and all(unique_index(candidate.findall(tag), attr) is not None
                                                  for tag, attr in id_attrs.items())
                    if part == NUMBERING_PART:
                        existing_ids = {n.get(w_tag("numId")) for n in expected.findall(w_tag("num"))}
                        added_ids = {n.get(w_tag("numId")) for n in candidate.findall(w_tag("num"))} - existing_ids
                        # Validate new decimal marker fonts without treating the
                        # candidate as authority for changes to existing definitions.
                        projected = deepcopy(candidate)
                        check("Generated decimal marker typography",
                              final.decimal_fonts(new.getparent(), projected, "Arial", allowed_ids=added_ids) == 0)
                check(f"Existing {part} definitions", preserved)

            else:
                check(
                    f"Existing {part} definitions",
                    False,
                    "Required for this validator profile.",
                )

        # Expected source projections are derived only from verified original
        # structure. No converted content is used to authorize changes.
        repaired_entries = repair_pp_cache(old) if sap_toc else 0
        record_groups = [g for table in old.findall(w_tag("tbl")) if (g := nested_group(table)) is not None] if sap_records else []
        for group in record_groups:
            add_record_labels(group)

        cover = (
            cover_wrappers(old)
            if sap_cover
            else set()
        )

        check(
            "Text node sequence (whitespace-normalized)",
            text_sequence(old, cover)
            == text_sequence(new, ()),
            {
                "authorized_cover_wrappers": len(cover),
                **({"rebuilt_toc_cache_entries": repaired_entries} if repaired_entries else {}),
            },
        )

        replacements = (
            expected_cover_pictures(old)
            if sap_cover
            else {}
        )

        overview_replacements = (
            expected_overview_pictures(old)
            if sap_overview
            else {}
        )
        replacements.update(overview_replacements)
        # Reorder only the verified decorative cover picture in the expected
        # source projection. Unrelated drawings/text retain exact order.
        moved_logo = projected_cover_logo(old) if sap_presentation and sap_cover and not logo_count else 0
        if sap_presentation:
            check("SAP presentation authorization", not moved_logo or bool(replacements),
                  {"authorized_cover_logo_relocations": moved_logo})


        expressions = (
            (
                "Drawings",
                ".//wp:inline | .//wp:anchor",
            ),
            ("Legacy pictures", ".//w:pict"),
            ("Symbols", ".//w:sym"),
            ("Hyperlinks", ".//w:hyperlink"),
            ("Bookmark starts", ".//w:bookmarkStart"),
            ("Bookmark ends", ".//w:bookmarkEnd"),
            ("Section properties", ".//w:sectPr"),
            ("Simple fields", ".//w:fldSimple"),
        )

        for name, expression in expressions:
            left = elements(
                old,
                expression,
                cover,
                replacements,
            )
            right = elements(new, expression)

            check(
                name,
                left == right,
                {
                    "expected": len(left),
                    "actual": len(right),
                    **(
                        {"authorized_overview_pictures": len(overview_replacements)}
                        if name == "Drawings"
                        else {}
                    ),
                },
            )

        check(
            "Text and object sequence",
            reading_sequence(old, cover, replacements)
            == reading_sequence(new, ()),
        )

        check(
            "Bookmark references",
            valid_bookmarks(new) and pageref_targets_valid(new),
        )

        check(
            "Document relationship references",
            valid_relationships(after, new),
        )

        if sap_presentation and sap_toc:
            project_toc_heading(old)
        old_tocs = toc_field(old)
        new_tocs = toc_field(new)

        valid = False

        if sap_toc:
            pair = (
                len(old_tocs) == len(new_tocs) == 1
                and len(old_tocs[0]["code"]) == 1
                and (
                    old_tocs[0]["code"][0].text or ""
                ).strip() in (OLD_TOC, NEW_TOC)
            )

            valid = bool(
                pair
                and STYLES in new_parts
                and sap_toc_valid(
                    new,
                    after.xml(STYLES),
                    new_tocs[0],
                )
            )

            check(
                "SAP heading hierarchy and TOC",
                valid,
            )

            check(
                "Complex field preservation",
                bool(
                    valid
                    and field_stream(old, old_tocs[0])
                    == field_stream(new, new_tocs[0])
                ),
            )

        else:
            check(
                "Complex field preservation",
                field_stream(old) == field_stream(new),
            )

        check(
            "TOC content controls",
            toc_control_signatures(old_tocs, old_tocs[0] if valid else None)
            == toc_control_signatures(new_tocs, new_tocs[0] if valid else None),
        )

        tables = len(xp(new, ".//w:tbl"))

        check(
            "Table-free main document",
            tables == 0,
            tables,
        )

        check(
            "Native list references",
            NUMBERING_PART in new_parts
            and valid_lists(
                new,
                after.xml(NUMBERING_PART),
            ),
            len(xp(new, ".//w:pPr/w:numPr")),
        )

        if NUMBERING_PART in old_parts and NUMBERING_PART in new_parts:
            original_ids = {n.get(w_tag("numId")) for n in before.xml(NUMBERING_PART).findall(w_tag("num"))} | {"0"}
            # Existing native list membership cannot silently change.
            old_lists = native_list_signatures(old, original_ids)
            if old_lists:
                check("Existing native list membership", old_lists == native_list_signatures(new, original_ids), len(old_lists))
            if record_groups:
                check("SAP nested record lists", record_lists_valid(new, record_groups, after.xml(NUMBERING_PART), original_ids), len(record_groups))

        if sap_story:
            titles = xp(new, "./w:p[w:pPr/w:pStyle[@w:val='Heading1']]")
            story_sections = xp(new, "./w:p[w:pPr/w:pStyle[@w:val='Heading2']]")
            check("Global Bike Story heading hierarchy", len(titles) == 1 and titles[0] is new[0]
                  and tuple(layout_text(p) for p in story_sections) == STORY_HEADINGS
                  and not new_tocs and STYLES in new_parts
                  and all(xp(after.xml(STYLES), f"./w:style[@w:styleId='Heading{i}']/w:pPr/w:outlineLvl/@w:val") == [str(i - 1)] for i in (1, 2)))

        if STYLES in new_parts:
            styles = unique_index(
                after.xml(STYLES).findall(w_tag("style")),
                w_tag("styleId"),
            )

            check(
                "Paragraph style references",
                styles is not None
                and all(
                    s in styles
                    for s in xp(
                        new,
                        ".//w:pPr/w:pStyle/@w:val",
                    )
                ),
            )

        inventory = alt_inventory(new)

        if inventory["missing_description_candidates"]:
            review(
                "Alt-text candidates",
                len(
                    inventory[
                        "missing_description_candidates"
                    ]
                ),
            )

        else:
            check(
                "Alt-text descriptions present or declared decorative",
                True,
            )

        if new_tocs:
            review(
                "TOC rendering and page numbers",
                "Update the entire TOC in Word and "
                "verify the cached results.",
            )

        review(
            "Manual accessibility verification",
            "Check reading order, meaningful descriptions, "
            "visual formatting and screen-reader behavior.",
        )

    totals = Counter(
        item["status"]
        for item in checks
    )

    return {
        "source": str(source),
        "converted": str(converted),
        "status": (
            "FAIL" if totals["FAIL"]
            else "REVIEW" if totals["REVIEW"]
            else "PASS"
        ),
        "integrity_passed": not totals["FAIL"],
        "counts": {
            status: totals[status]
            for status in ("PASS", "FAIL", "REVIEW")
        },
        "checks": checks,
        "alt_text": inventory,
    }


def main(argv=None, *, prog=None):
    parser = argparse.ArgumentParser(
        description=__doc__
    )

    parser.add_argument(
        "--source", type=Path, required=True
    )

    parser.add_argument(
        "--converted", type=Path, required=True
    )

    parser.add_argument(
        "--report", type=Path
    )

    parser.add_argument(
        "--sap-cover", action="store_true"
    )

    parser.add_argument(
        "--sap-toc", action="store_true"
    )

    parser.add_argument(
        "--sap-overview", action="store_true",
        help="Authorize verified mixed SAP Overview picture positioning changes",
    )

    parser.add_argument("--sap-records", action="store_true", help="Authorize verified nested SAP record-list transformations")
    parser.add_argument("--sap-story", action="store_true", help="Verify the Global Bike Story heading hierarchy")
    parser.add_argument("--sap-presentation", action="store_true", help="Authorize verified SAP presentation formatting and first-page cover logo relocation")

    if prog is not None:
        parser.prog = prog

    args = parser.parse_args(argv)

    try:
        result = validate(
            args.source,
            args.converted,
            sap_cover=args.sap_cover,
            sap_toc=args.sap_toc,
            sap_overview=args.sap_overview,
            sap_records=args.sap_records,
            sap_story=args.sap_story,
            sap_presentation=args.sap_presentation,
        )

        if args.report:
            with args.report.open(
                "x", encoding="utf-8"
            ) as handle:
                json.dump(
                    result,
                    handle,
                    indent=2,
                    ensure_ascii=False,
                )

                handle.write("\n")

    except (
        OSError,
        ValueError,
        BadZipFile,
        etree.XMLSyntaxError,
    ) as exc:
        parser.exit(
            2,
            f"Validation error: {exc}\n",
        )

    for item in result["checks"]:
        print(
            f'{item["status"]:6} {item["name"]}'
        )

        if (
            item["status"] != "PASS"
            and item["detail"] is not None
        ):
            print(f'       {item["detail"]}')

    print(result["counts"])
    print(f'Overall: {result["status"]}')

    return int(result["status"] == "FAIL")


if __name__ == "__main__":
    raise SystemExit(main())
