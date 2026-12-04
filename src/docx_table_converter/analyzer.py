"""Main-document inventory and table classification."""

from pathlib import Path

from .classifier import classify_table
from .constants import DOCUMENT_PART, NS, NUMBERING_PART, w_tag
from .package import DocxPackage


def xpath(element, expression):
    return element.xpath(expression, namespaces=NS)


def count(element, expression: str) -> int:
    return len(xpath(element, expression))


def table_details(table, number: int) -> dict:
    rows = xpath(table, "./w:tr")
    cells = [xpath(row, "./w:tc") for row in rows]

    return {
        "number": number,
        "classification": classify_table(table),
        "rows": len(rows),
        "cells_per_row": [len(row) for row in cells],
        "grid_columns": count(table, "./w:tblGrid/w:gridCol"),
        "merge_markers_in_subtree": count(
            table,
            ".//w:gridSpan | .//w:vMerge | .//w:hMerge",
        ),
        "nested_tables": count(table, ".//w:tbl"),
        "drawings_in_subtree": count(table, ".//w:drawing"),
        "symbols_in_subtree": count(table, ".//w:sym"),
        "preview": [
            [" ".join(xpath(cell, "./w:p//w:t/text()"))[:120] for cell in row]
            for row in cells[:3]
        ],
    }


def analyze(path: str | Path) -> dict:
    with DocxPackage(path) as package:
        root = package.xml(DOCUMENT_PART)
        body = root.find(w_tag("body"))

        if body is None:
            raise ValueError("Main document has no body.")

        direct_tables = xpath(body, "./w:tbl")
        drawing_properties = xpath(body, ".//wp:docPr")
        media = package.media_hashes()

        return {
            "source": str(path),
            "scope": (
                "Main document body XML; media hashes "
                "cover word/media/ in the package."
            ),
            "top_level_tables": len(direct_tables),
            "all_main_document_tables": count(body, ".//w:tbl"),
            "paragraphs": count(body, ".//w:p"),
            "drawings": count(body, ".//w:drawing"),
            "inline_drawings": count(body, ".//wp:inline"),
            "anchored_drawings": count(body, ".//wp:anchor"),
            "legacy_picture_elements": count(body, ".//w:pict"),
            "symbol_elements": count(body, ".//w:sym"),
            "hyperlink_elements": count(body, ".//w:hyperlink"),
            "explicit_numbered_paragraphs": count(body, ".//w:pPr/w:numPr"),
            "has_numbering_part": (NUMBERING_PART in package.parts),
            "media_files": len(media),
            "media_sha256": media,
            "drawing_properties": [
                {
                    "id": item.get("id"),
                    "name": item.get("name"),
                    "title": item.get("title"),
                    "description": item.get("descr"),
                }
                for item in drawing_properties
            ],
            "symbols": [
                {
                    "font": item.get(w_tag("font")),
                    "char": item.get(w_tag("char")),
                }
                for item in xpath(body, ".//w:sym")
            ],
            "tables": [
                table_details(table, index)
                for index, table in enumerate(direct_tables, 1)
            ],
        }
