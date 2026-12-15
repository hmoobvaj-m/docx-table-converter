"""Explicit, conservative metadata-table conversion."""

import argparse
from copy import deepcopy
from pathlib import Path
import os
import sys
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile, ZipFile

from lxml import etree

from .classifier import classify_table
from .remaining_layouts import (
    plan_extended, nested_group, permitted_native_numbering, add_record_labels,
    heading as layout_heading, frame_allowed, INLINE_FRAME, xp as layout_xp,
)
from .navigation import repair_pp_cache, normalize_verified_headings
from .toc_layout import plan_toc_wrapper
from .mixed_overview import mixed_overview_plan, plan_mixed_overview
from .sap_section import (
    employee_group,
    normalize_employees,
    plan_section,
)

from .sap_instructional import (
    align_margin,
    plan_instructional,
    standalone_bullet_levels,
)
from .cover_layout import normalize_cover
from .cover_picture import (
    apply_cover_picture,
    plan_cover_picture,
)
from .constants import DOCUMENT_PART, NS, NUMBERING_PART, w_tag
from .numbering import import_list, load_reference_levels
from .package import DocxPackage
from .section_formatting import normalize_sections
from .fields import configure_toc
from .list_normalization import normalize_multiline_lists
from .formatting import (
    STYLES_PART,
    normalize_generated_lists,
)
from .pagination import normalize_pagination
from .presentation import normalize_presentation
from . import final_presentation as final
from .sap_cover import DROP_PARAGRAPH, plan_cover

RELS_PART = "word/_rels/document.xml.rels"
NUM_REL = NS["r"] + "/numbering"
NUM_TYPE = (
    "application/vnd.openxmlformats-officedocument." "wordprocessingml.numbering+xml"
)


def signature(node):
    return (
        node.tag,
        tuple(sorted(node.attrib.items())),
        node.text,
        tuple((signature(child), child.tail) for child in node),
    )


def paragraph_payload(root, excluded=()):
    return [
        tuple(
            (signature(child), child.tail) for child in p if child.tag != w_tag("pPr")
        )
        for p in root.iter(w_tag("p"))
        if p not in excluded
    ]


def plan_table(table):
    kind = classify_table(table)["kind"]
    extended = plan_extended(table)
    if extended is not None:
        return extended

    if kind == "SAP_MIXED_OVERVIEW_TOC_LAYOUT":
        return plan_mixed_overview(table)

    if kind == "SAP_TOC_LAYOUT":
        return plan_toc_wrapper(table)

    if kind not in {
        "LABEL_VALUE",
        "SAP_COVER_PAGE",
        "SAP_INSTRUCTIONAL_LAYOUT",
        "SAP_SECTION_LAYOUT",
    }:
        raise ValueError("Unsupported table conversion strategy.")

    forbidden = (
        "numPr",
        "sectPr",
        "framePr",
        "ins",
        "del",
        "moveFrom",
        "moveTo",
        "pPrChange",
        "rPrChange",
        "tblPrChange",
        "trPrChange",
        "tcPrChange",
        "cellIns",
        "cellDel",
        "cellMerge",
        "sdt",
        "customXml",
        "object",
    )

    # Existing list references are preserved only in verified instructional
    # main-column paragraphs. Inline heading frames are narrowly recognized.
    for tag in forbidden:
        found = list(table.iter(w_tag(tag)))
        if not found:
            continue
        if tag == "numPr" and kind == "SAP_INSTRUCTIONAL_LAYOUT":
            continue
        if tag == "framePr" and kind in {"SAP_INSTRUCTIONAL_LAYOUT", "SAP_SECTION_LAYOUT"}:
            h = layout_heading(table)
            if h is not None and all(f.getparent() is h.find(w_tag("pPr")) and frame_allowed(f, INLINE_FRAME) for f in found):
                continue
        raise ValueError("Existing numbering or unsupported revision/content markup.")

    if kind == "SAP_INSTRUCTIONAL_LAYOUT":
        plan = plan_instructional(table)
        if not permitted_native_numbering(table, plan):
            raise ValueError("Existing numbering requires preserved main-column paragraphs.")
        return plan

    if kind == "SAP_SECTION_LAYOUT":
        return plan_section(table)

    if table.xpath('.//*[local-name()="AlternateContent"]'):
        raise ValueError("AlternateContent requires manual review.")

    if kind == "SAP_COVER_PAGE":
        return plan_cover(table)

    plan = []

    for row in table.findall(w_tag("tr")):
        label, value = row.findall(w_tag("tc"))

        plan.append((label.find(w_tag("p")), 0))

        for paragraph in value.findall(w_tag("p")):
            has_content = any(child.tag != w_tag("pPr") for child in paragraph)

            plan.append((paragraph, 1 if has_content else None))

    return plan


def apply_list(paragraph, num_id, level, levels):
    if level is None:
        return

    props = paragraph.find(w_tag("pPr"))

    if props is None:
        props = etree.Element(w_tag("pPr"))
        paragraph.insert(0, props)

    num = etree.Element(w_tag("numPr"))

    etree.SubElement(num, w_tag("ilvl")).set(w_tag("val"), str(level))

    etree.SubElement(num, w_tag("numId")).set(w_tag("val"), str(num_id))

    before = {
        w_tag(name)
        for name in (
            "pStyle",
            "keepNext",
            "keepLines",
            "pageBreakBefore",
            "framePr",
            "widowControl",
        )
    }

    index = 0

    while index < len(props) and props[index].tag in before:
        index += 1

    props.insert(index, num)

    # Direct indentation can override list indentation.
    indent = props.find(w_tag("ind"))

    if indent is not None:
        reference = levels[level].find(f"{w_tag('pPr')}/{w_tag('ind')}")

        if reference is None:
            raise ValueError("Reference indentation is missing.")

        for name in (
            "left",
            "start",
            "leftChars",
            "startChars",
            "firstLine",
            "firstLineChars",
            "hanging",
            "hangingChars",
        ):
            indent.attrib.pop(w_tag(name), None)

        indent.attrib.update(reference.attrib)


def check_numbering_part(package):
    if NUMBERING_PART not in package.parts or RELS_PART not in package.parts:
        raise ValueError("An existing conventional numbering part is required.")

    rels = [node for node in package.xml(RELS_PART) if node.get("Type") == NUM_REL]

    if (
        len(rels) != 1
        or rels[0].get("Target")
        not in {
            "numbering.xml",
            "/word/numbering.xml",
        }
        or rels[0].get("TargetMode", "Internal") != "Internal"
    ):
        raise ValueError("Unsupported numbering relationship.")

    types = [
        node
        for node in package.xml("[Content_Types].xml")
        if node.get("PartName") == "/" + NUMBERING_PART
    ]

    if len(types) != 1 or types[0].get("ContentType") != NUM_TYPE:
        raise ValueError("Unsupported numbering content type.")


def dump(root):
    return etree.tostring(
        root,
        encoding="UTF-8",
        xml_declaration=True,
        standalone=True,
    )


def convert(
    source,
    reference,
    output,
    selected,
    *,
    normalize_cover_layout=False,
    normalize_pagination_layout=False,
    normalize_list_formatting=False,
    normalize_multiline=False,
    normalize_section_layout=False,
    update_toc=False,
    normalize_presentation_layout=False,
):
    source, reference, output = map(Path, (source, reference, output))

    if output.exists() or output.resolve() in {
        source.resolve(),
        reference.resolve(),
    }:
        raise ValueError("Output must be a new file.")

    if not selected or len(set(selected)) != len(selected):
        raise ValueError("Select unique, 1-based table numbers.")

    levels = load_reference_levels(reference)

    with DocxPackage(source) as package:
        if any(part.startswith("_xmlsignatures/") for part in package.parts):
            raise ValueError("Digitally signed documents are unsupported.")

        check_numbering_part(package)

        root = package.xml(DOCUMENT_PART)
        body = root.find(w_tag("body"))

        if body is None:
            raise ValueError("Main document has no body.")

        tables = body.findall(w_tag("tbl"))

        if any(i < 1 or i > len(tables) for i in selected):
            raise ValueError("Invalid top-level table number.")

        # Rebuild a known stale generated cache only during full TOC-enabled
        # conversion. The original package remains read-only.
        repaired_entries = repair_pp_cache(body) if update_toc and set(selected) == set(range(1, len(tables) + 1)) else 0
        plans = [(tables[i - 1], plan_table(tables[i - 1])) for i in sorted(selected)]
        record_groups = [group for table, _ in plans if (group := nested_group(table)) is not None]
        verified_headings = [h for table, _ in plans if (h := layout_heading(table)) is not None
                             and classify_table(table)["kind"] in {
                                 "SAP_SECTION_LAYOUT", "SAP_MIXED_OVERVIEW_TOC_LAYOUT", "SAP_INSTRUCTIONAL_LAYOUT"}]
        inline_frames = [f for h in verified_headings for f in layout_xp(h, "./w:pPr/w:framePr")
                         if frame_allowed(f, INLINE_FRAME)]

        cover_pictures = [
            picture
            for table, _ in plans
            if classify_table(table)["kind"] == "SAP_COVER_PAGE"
            and (picture := plan_cover_picture(table)) is not None
        ]

        mixed_overviews = [
            plan for table, _ in plans
            if classify_table(table)["kind"] == "SAP_MIXED_OVERVIEW_TOC_LAYOUT"
            and (plan := mixed_overview_plan(table)) is not None
        ]

        removed_paragraphs = {
            paragraph
            for _, plan in plans
            for paragraph, level in plan
            if level == DROP_PARAGRAPH
        }

        original_payload = paragraph_payload(root, removed_paragraphs)
        original_controls = [signature(n) for n in root.iter(w_tag("sdt"))]

        numbering = package.xml(NUMBERING_PART)

        original_numbering = [signature(node) for node in numbering]

        untouched = {
            name: package.digest(name)
            for name in package.parts
            if name
            not in {
                DOCUMENT_PART,
                NUMBERING_PART,
            }
        }

        media = package.media_hashes()
        existing_nodes = list(numbering)

        expected_body = []

        selected_tables = {table: plan for table, plan in plans}

        for child in body:
            if child in selected_tables:
                expected_body.extend(
                    p for p, level in selected_tables[child] if level != DROP_PARAGRAPH
                )
            else:
                expected_body.append(child)

        # Transform the existing XML nodes in place.
        section_groups = [
            (employee_group(table), False)
            for table, _ in plans
            if classify_table(table)["kind"] == "SAP_SECTION_LAYOUT"
        ]

        section_groups.extend((plan.group, plan.tab_separated) for plan in mixed_overviews)

        for table, plan in plans:
            instructional = classify_table(table)["kind"] == "SAP_INSTRUCTIONAL_LAYOUT"

            table_levels = standalone_bullet_levels(levels) if instructional else levels

            num_id = None

            index = body.index(table)

            for paragraph, level in plan:
                if level == DROP_PARAGRAPH:
                    continue

                if level is not None:
                    if num_id is None:
                        num_id = import_list(numbering, table_levels)

                    apply_list(
                        paragraph,
                        num_id,
                        level,
                        table_levels,
                    )

                    if instructional:
                        align_margin(paragraph)

                elif instructional:
                    # Start an independent bullet group after
                    # intervening instructional paragraphs.
                    num_id = None

                body.insert(index, paragraph)
                index += 1

            body.remove(table)

        if paragraph_payload(root) != original_payload or list(body) != expected_body:
            raise ValueError("Paragraph content or order changed unexpectedly.")

        if [signature(n) for n in root.iter(w_tag("sdt"))] != original_controls:
            raise ValueError("Content control changed unexpectedly.")

        if [signature(node) for node in existing_nodes] != original_numbering:
            raise ValueError("Existing numbering changed unexpectedly.")

        for picture in cover_pictures:
            apply_cover_picture(picture)

        layout_report = {}
        if repaired_entries:
            layout_report["toc_cache_entries_rebuilt"] = repaired_entries
        # Source paragraph payload was checked before adding record labels.
        # Import independent decimal/bullet lists for each nested data table.
        for group in record_groups:
            add_record_labels(group)
            record_num = import_list(numbering, levels)
            for record in group.records:
                for index, paragraph in enumerate(record):
                    apply_list(paragraph, record_num, 0 if index == 0 else 1, levels)
                    align_margin(paragraph)
        if record_groups:
            layout_report["nested_data_tables_converted"] = len(record_groups)
            layout_report["data_records_created"] = sum(len(group.records) for group in record_groups)
        # Frame properties are placement-only; all run content stays intact.
        for frame in inline_frames:
            frame.getparent().remove(frame)
        for plan in mixed_overviews:
            if plan.anchor is not None:
                plan.anchor.getparent().replace(plan.anchor, plan.inline)
        if mixed_overviews:
            layout_report["overview_pictures_inlined"] = sum(
                plan.anchor is not None for plan in mixed_overviews
            )

        if normalize_cover_layout:
            layout_report.update(normalize_cover(root))

        if cover_pictures:
            layout_report["cover_pictures_inlined"] = len(
                cover_pictures
            )

        if section_groups:
            layout_report["section_employee_bullets_created"] = sum(
                normalize_employees(
                    group,
                    numbering,
                    levels,
                    import_list,
                    apply_list,
                    tab_separated=tab_separated,
                )
                for group, tab_separated in section_groups
            )

        if normalize_pagination_layout:
            layout_report.update(normalize_pagination(root))

        formatted_styles = None

        if normalize_list_formatting:
            original_ids = {
                node.get(w_tag("numId"))
                for node in existing_nodes
                if node.tag == w_tag("num")
            }

            generated_ids = {
                node.get(w_tag("numId")) for node in numbering.findall(w_tag("num"))
            } - original_ids

            styles = package.xml(STYLES_PART)

            with DocxPackage(reference) as reference_package:
                reference_styles = reference_package.xml(STYLES_PART)

            formatting_report = normalize_generated_lists(
                root,
                styles,
                reference_styles,
                generated_ids,
            )

            layout_report.update(formatting_report)

            if formatting_report["formatted_list_paragraphs"]:
                formatted_styles = dump(styles)

                # This is now an explicitly modified package part.
                untouched.pop(STYLES_PART, None)

        if normalize_multiline:
            original_ids = {
                node.get(w_tag("numId"))
                for node in existing_nodes
                if node.tag == w_tag("num")
            }

            generated_ids = {
                node.get(w_tag("numId"))
                for node in numbering.findall(w_tag("num"))
            } - original_ids

            layout_report.update(
                normalize_multiline_lists(
                    root,
                    numbering,
                    generated_ids,
                )
            )

        if normalize_section_layout:
            destination_styles = package.xml(STYLES_PART)

            with DocxPackage(reference) as reference_package:
                section_reference_styles = reference_package.xml(
                    STYLES_PART
                )

            layout_report.update(
                normalize_sections(
                    root,
                    destination_styles,
                    section_reference_styles,
                )
            )
            layout_report["semantic_headings_normalized"] = normalize_verified_headings(body, verified_headings)

        if update_toc:
            layout_report.update(
                configure_toc(root)
            )

        if normalize_presentation_layout:
            # Run only after the verified semantic headings and native lists exist.
            generated_ids = {
                node.get(w_tag("numId")) for node in numbering.findall(w_tag("num"))
            } - {
                node.get(w_tag("numId")) for node in existing_nodes if node.tag == w_tag("num")
            }
            with DocxPackage(reference) as reference_package:
                layout_report.update(normalize_presentation(
                    root, package.xml(STYLES_PART), reference_package.xml(STYLES_PART),
                    verified_headings, generated_ids,
                    cover_logos=[picture.paragraph for picture in cover_pictures],
                ))

        final_changes = {}
        if normalize_presentation_layout:
            # Authorization originates in the unchanged source package. Compare
            # the candidate's plan to that projection before publishing anything.
            source_root = package.xml(DOCUMENT_PART)
            source_parts = final.package_parts(package)
            source_logo_count, expected_footer = final.relocate_logo(
                source_root, source_parts, source=True,
            )
            logo_count, final_changes = final.relocate_logo(root, source_parts)
            if (logo_count != source_logo_count or set(final_changes) != set(expected_footer)
                    or any(not final.same_xml(data, expected_footer[name])
                           for name, data in final_changes.items())):
                raise ValueError("Final logo relocation differs from verified source projection.")
            # Original definitions are selected from original usage; generated
            # decimal markers also need explicit fonts in their numbering levels.
            styles = (etree.fromstring(formatted_styles) if formatted_styles is not None
                      else package.xml(STYLES_PART))
            with DocxPackage(reference) as ref:
                font, size = final.reference_profile(ref.xml(STYLES_PART))
            if (font, size) != ("Arial", "24"):
                raise ValueError("Final SAP presentation requires the approved Arial 12 pt reference.")
            toc_count = final.toc_styles(source_root, styles, font, size) if update_toc else 0
            decimal_count = final.decimal_fonts(source_root, numbering, font)
            decimal_count += final.decimal_fonts(root, numbering, font, allowed_ids=generated_ids)
            if toc_count:
                formatted_styles = dump(styles)
                untouched.pop(STYLES_PART, None)
            for name in final_changes:
                untouched.pop(name, None)
            layout_report.update(presentation_footer_logos_relocated=logo_count,
                                 presentation_toc_styles_normalized=toc_count,
                                 presentation_decimal_levels_normalized=decimal_count)

        expected_payload = paragraph_payload(root)

        changes = {
            DOCUMENT_PART: dump(root),
            NUMBERING_PART: dump(numbering),
        }

        if formatted_styles is not None:
            changes[STYLES_PART] = formatted_styles
        changes.update(final_changes)

        output.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

        with NamedTemporaryFile(
            dir=output.parent,
            delete=False,
        ) as handle:
            temporary = Path(handle.name)

        try:
            with ZipFile(temporary, "w") as archive:
                for info in package.archive.infolist():
                    data = (
                        changes[info.filename]
                        if info.filename in changes
                        else package.archive.read(info)
                    )

                    archive.writestr(
                        deepcopy(info),
                        data,
                    )

                for name in sorted(set(final_changes) - set(package.parts)):
                    archive.writestr(name, final_changes[name])

            with DocxPackage(temporary) as candidate:
                if set(candidate.parts) != set(package.parts) | set(final_changes):
                    raise ValueError("Package part inventory changed.")

                if any(
                    candidate.digest(name) != digest
                    for name, digest in untouched.items()
                ):
                    raise ValueError("An unrelated package part changed.")

                if candidate.media_hashes() != media:
                    raise ValueError("Media integrity check failed.")

                if paragraph_payload(candidate.xml(DOCUMENT_PART)) != expected_payload:
                    raise ValueError("Saved paragraph content changed.")

                for name, data in changes.items():
                    if candidate.archive.read(name) != data:
                        raise ValueError(
                            "Saved XML differs from the planned transformation."
                        )

            # Publish only a validated file without overwriting.
            os.link(temporary, output)

        finally:
            temporary.unlink(missing_ok=True)

    return {
        "converted_tables": len(plans),
        **layout_report,
        "removed_empty_paragraphs": len(removed_paragraphs),
        "remaining_top_level_tables": (len(tables) - len(plans)),
        "media_files_verified": len(media),
        "output": str(output),
    }


def main(argv=None, *, prog=None):
    parser = argparse.ArgumentParser(description=__doc__)

    parser.add_argument(
        "source",
        type=Path,
    )

    parser.add_argument(
        "--reference",
        required=True,
        type=Path,
    )

    parser.add_argument(
        "--output",
        required=True,
        type=Path,
    )

    selection = parser.add_mutually_exclusive_group(required=True)
    selection.add_argument(
        "--tables",
        required=False,
        nargs="+",
        type=int,
    )
    selection.add_argument(
        "--profile",
        choices=("sap-case-study",),
        help="Select and validate a recognized SAP case study automatically",
    )

    parser.add_argument(
        "--normalize-cover",
        action="store_true",
        help="Normalize a recognized SAP floating cover layout",
    )

    parser.add_argument(
        "--normalize-pagination",
        action="store_true",
        help="Normalize recognized SAP section page breaks",
    )

    parser.add_argument(
        "--normalize-formatting",
        action="store_true",
        help="Apply approved reference list formatting",
    )

    parser.add_argument(
        "--normalize-multiline-lists",
        action="store_true",
        help="Split verified multiline supplemental list values",
    )

    parser.add_argument(
        "--normalize-sections",
        action="store_true",
        help="Normalize SAP heading hierarchy and section metadata",
    )

    parser.add_argument(
        "--update-toc",
        action="store_true",
        help="Configure the TOC and request field recalculation",
    )

    if prog is not None:
        parser.prog = prog

    args = parser.parse_args(argv)

    if args.profile is not None:
        from lxml.etree import XMLSyntaxError
        from .profiles import ProfileValidationError, run_profile

        if any((
            args.normalize_cover,
            args.normalize_pagination,
            args.normalize_formatting,
            args.normalize_multiline_lists,
            args.normalize_sections,
            args.update_toc,
        )):
            parser.error(
                "--profile cannot be combined with "
                "manual normalization flags"
            )

        try:
            result = run_profile(
                args.source,
                args.reference,
                args.output,
                profile=args.profile,
            )

        except ProfileValidationError as exc:
            parser.exit(
                1,
                f"Validation failed: {exc}\n",
            )

        except (
            OSError,
            ValueError,
            RuntimeError,
            BadZipFile,
            XMLSyntaxError,
        ) as exc:
            parser.exit(
                2,
                f"Profile conversion error: {exc}\n",
            )

        print(f"Profile: {args.profile}")
        print(f"Converted tables: {len(result['tables'])}")
        print(f"Validation: {result['validation']['counts']}")

        for check in result["validation"]["checks"]:
            if check["status"] == "REVIEW":
                print(f"REVIEW: {check['name']}")

        print(f"Output: {result['output']}")
        print(
            "Integrity checks passed; "
            "visual and screen-reader review required."
        )

        return 0

    try:
        report = convert(
            args.source,
            args.reference,
            args.output,
            args.tables,
            normalize_cover_layout=args.normalize_cover,
            normalize_pagination_layout=args.normalize_pagination,
            normalize_list_formatting=args.normalize_formatting,
            normalize_multiline=args.normalize_multiline_lists,
            normalize_section_layout=args.normalize_sections,
            update_toc=args.update_toc,
        )

    except (
        OSError,
        BadZipFile,
        ValueError,
        KeyError,
        RuntimeError,
        etree.XMLSyntaxError,
    ) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    for key, value in report.items():
        print(f"{key.replace('_', ' ').capitalize()}: {value}")

    print("Integrity checks passed; " "visual and screen-reader review required.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())


def test_formatting_integration(cover_source, reference, tmp_path):
    from docx_table_converter.constants import w_tag
    from docx_table_converter.formatting import STYLES_PART

    with ZipFile(reference) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}

    parts[STYLES_PART] = f"""
        <w:styles xmlns:w="{NS['w']}">
            <w:docDefaults>
                <w:rPrDefault>
                    <w:rPr>
                        <w:sz w:val="24"/>
                        <w:szCs w:val="24"/>
                    </w:rPr>
                </w:rPrDefault>
                <w:pPrDefault>
                    <w:pPr>
                        <w:spacing w:after="160"
                            w:line="278"
                            w:lineRule="auto"/>
                    </w:pPr>
                </w:pPrDefault>
            </w:docDefaults>

            <w:style w:type="paragraph"
                w:styleId="Normal">
                <w:rPr>
                    <w:rFonts w:ascii="Arial"
                        w:hAnsi="Arial"/>
                </w:rPr>
            </w:style>

            <w:style w:type="paragraph"
                w:styleId="ListParagraph">
                <w:basedOn w:val="Normal"/>
                <w:pPr>
                    <w:contextualSpacing/>
                </w:pPr>
            </w:style>
        </w:styles>
    """.encode()

    with ZipFile(reference, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    output = tmp_path / "formatted.docx"

    result = convert(
        cover_source,
        reference,
        output,
        [1],
        normalize_list_formatting=True,
    )

    assert result["formatted_list_paragraphs"] == 6
    assert result["skipped_list_paragraphs"] == 0

    style_id = result["list_style_id"]

    with (
        DocxPackage(cover_source) as before,
        DocxPackage(output) as after,
    ):
        old_styles = before.xml(STYLES_PART)
        new_styles = after.xml(STYLES_PART)

        old_definitions = old_styles.findall(w_tag("style"))

        new_definitions = new_styles.findall(w_tag("style"))

        assert len(new_definitions) == (len(old_definitions) + 1)

        assert [signature(node) for node in old_definitions] == [
            signature(node) for node in new_definitions[:-1]
        ]

        root = after.xml(DOCUMENT_PART)

        numbered_styles = root.xpath(
            "//w:p[w:pPr/w:numPr]/" "w:pPr/w:pStyle/@w:val",
            namespaces=NS,
        )

        assert numbered_styles == [style_id] * 6

        assert before.media_hashes() == after.media_hashes()

    assert len(Document(output).tables) == 1
