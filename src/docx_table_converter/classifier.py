"""Conservative table classification; never authorizes conversion."""

from lxml import etree

from .constants import NS, w_tag
from .sap_layout import classify_sap_layout
from .toc_layout import toc_wrapper_nodes
from .mixed_overview import mixed_overview_plan
from .remaining_layouts import classify_extended

METADATA_LABELS = frozenset(
    {
        "product",
        "produkt",
        "level",
        "focus",
        "fokus",
        "authors",
        "author",
        "autoren",
        "autor",
        "last change",
        "last update",
        "letzte änderung",
    }
)


def xpath(element, expression):
    return etree.XPath(expression, namespaces=NS)(element)


def result(kind: str, strategy: str, reason: str) -> dict:
    return {
        "kind": kind,
        "strategy": strategy,
        "reason": reason,
        "requires_review": True,
    }


def label_text(cell) -> str:
    paragraphs = xpath(cell, "./w:p")

    if len(paragraphs) != 1:
        return ""

    paragraph = paragraphs[0]

    if any(child.tag not in {w_tag("pPr"), w_tag("r")} for child in paragraph):
        return ""

    for run in xpath(paragraph, "./w:r"):
        if any(child.tag not in {w_tag("rPr"), w_tag("t")} for child in run):
            return ""

    text = "".join(xpath(paragraph, "./w:r/w:t/text()"))

    return " ".join(text.split()).rstrip(":").strip().casefold()


def has_value(cell) -> bool:
    return bool(
        any(text.strip() for text in xpath(cell, ".//w:t/text()"))
        or xpath(
            cell,
            ".//w:drawing | .//w:pict | .//w:sym",
        )
    )


def classify_table(table) -> dict:
    if toc_wrapper_nodes(table) is not None:
        return result(
            "SAP_TOC_LAYOUT",
            "sap_toc_linear",
            "Verified single-cell native TOC wrapper.",
        )

    if mixed_overview_plan(table) is not None:
        return result(
            "SAP_MIXED_OVERVIEW_TOC_LAYOUT",
            "sap_mixed_overview_toc_linear",
            "Verified mixed Process Overview and native TOC layout.",
        )

    extended = classify_extended(table)
    if extended is not None:
        strategies = {
            "SAP_INSTRUCTIONAL_LAYOUT": "sap_instructional_linear",
            "SAP_SECTION_LAYOUT": "sap_section_linear",
            "SAP_EMPTY_HEADING_LAYOUT": "sap_empty_heading_linear",
        }
        return result(extended, strategies[extended], "Verified additional SAP layout variant.")

    sap_candidate = classify_sap_layout(table)

    if sap_candidate is not None:
        return sap_candidate

    rows = xpath(table, "./w:tr")
    cells = [xpath(row, "./w:tc") for row in rows]

    if xpath(
        table,
        ".//w:tbl | .//w:gridSpan | .//w:vMerge | "
        ".//w:hMerge | .//w:gridBefore | .//w:gridAfter",
    ):
        return result(
            "COMPLEX",
            "manual_review",
            "Nested, merged, or offset cells.",
        )

    if xpath(table, ".//wp:anchor | .//w:object"):
        return result(
            "COMPLEX",
            "manual_review",
            "Floating drawing or embedded object.",
        )

    if (
        any(
            child.tag not in {w_tag("tblPr"), w_tag("tblGrid"), w_tag("tr")}
            for child in table
        )
        or any(
            child.tag not in {w_tag("trPr"), w_tag("tblPrEx"), w_tag("tc")}
            for row in rows
            for child in row
        )
        or any(
            child.tag not in {w_tag("tcPr"), w_tag("p")}
            for row in cells
            for cell in row
            for child in cell
        )
    ):
        return result(
            "COMPLEX",
            "manual_review",
            "Nonstandard or wrapped table content.",
        )

    widths = {len(row) for row in cells}

    grid_width = len(xpath(table, "./w:tblGrid/w:gridCol"))

    if not rows or len(widths) != 1 or 0 in widths or grid_width not in widths:
        return result(
            "COMPLEX",
            "manual_review",
            "Missing or inconsistent table grid.",
        )

    width = next(iter(widths))

    if width == 1:
        return result(
            "SINGLE_COLUMN",
            "linear_list",
            "One cell per row; verify reading order.",
        )

    headers = xpath(rows[0], "./w:trPr/w:tblHeader")

    if any(item.get(w_tag("val"), "true") in {"true", "1", "on"} for item in headers):
        return result(
            "DATA_TABLE",
            "header_value_groups",
            "First row has an explicit header marker.",
        )

    if width == 2 and len(rows) >= 2:
        labels = [label_text(row[0]) for row in cells]

        if (
            all(label in METADATA_LABELS for label in labels)
            and len(set(labels)) == len(labels)
            and all(has_value(row[1]) for row in cells)
        ):
            return result(
                "LABEL_VALUE",
                "numbered_categories",
                "Recognized metadata labels and nonempty values.",
            )

    return result(
        "UNKNOWN",
        "manual_review",
        "Insufficient evidence of table semantics.",
    )
