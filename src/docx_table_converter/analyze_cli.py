"""Command-line entry point for the read-only analyzer."""

import argparse
import json
import sys
from zipfile import BadZipFile

from lxml import etree

from .analyzer import analyze


def main(argv=None, *, prog=None) -> int:
    parser = argparse.ArgumentParser(description="Inspect a DOCX without modifying it.")

    parser.add_argument(
        "source",
        help="Path to a DOCX document",
    )

    parser.add_argument(
        "--json",
        action="store_true",
        help="Print full JSON inventory to stdout",
    )

    if prog is not None:
        parser.prog = prog

    args = parser.parse_args(argv)

    try:
        report = analyze(args.source)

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

    if args.json:
        print(
            json.dumps(
                report,
                indent=2,
                ensure_ascii=False,
            )
        )
        return 0

    print(f"Source: {report['source']}")
    print(f"Scope: {report['scope']}")

    for key in (
        "top_level_tables",
        "all_main_document_tables",
        "paragraphs",
        "drawings",
        "inline_drawings",
        "anchored_drawings",
        "legacy_picture_elements",
        "symbol_elements",
        "hyperlink_elements",
        "explicit_numbered_paragraphs",
        "media_files",
    ):
        label = key.replace("_", " ").capitalize()
        print(f"{label}: {report[key]}")

    for table in report["tables"]:
        print(
            f"\nTable {table['number']}: "
            f"{table['rows']} row(s); "
            f"cells per row: {table['cells_per_row']}"
        )

        print(
            f"  Merge markers: "
            f"{table['merge_markers_in_subtree']}; "
            f"nested tables: {table['nested_tables']}; "
            f"drawings: {table['drawings_in_subtree']}"
        )

        classification = table["classification"]

        print(f"  Classification: {classification['kind']}")
        print(f"  Strategy: {classification['strategy']}")
        print(f"  Reason: {classification['reason']}")
        print("  Manual review required: yes")

        for row in table["preview"]:
            print("  " + " | ".join(row))

    return 0
