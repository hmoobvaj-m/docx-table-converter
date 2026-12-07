"""Read-only presentation models and report I/O."""

import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory

INVENTORY = {
    "top_level_tables": "Top-level tables",
    "all_main_document_tables": "All main-document tables",
    "paragraphs": "Paragraphs",
    "drawings": "Drawings",
    "inline_drawings": "Inline drawings",
    "anchored_drawings": "Anchored drawings",
    "legacy_picture_elements": "Legacy pictures",
    "symbol_elements": "Symbols",
    "hyperlink_elements": "Hyperlinks",
    "explicit_numbered_paragraphs": "Native list paragraphs",
    "media_files": "Media files",
    "has_numbering_part": "Numbering part present",
}


def display(value):
    if value is None:
        return "Not recorded"
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (dict, list, tuple)):
        return json.dumps(value, ensure_ascii=False, default=str)
    return str(value)


def build_sections(result):
    if not isinstance(result, dict):
        raise ValueError("Expected a JSON report object.")

    summary = []
    sections = {"Summary": (("Property", "Value"), summary)}

    def add(label, value):
        summary.append((label, display(value)))

    def fields(data, labels):
        for key, label in labels.items():
            if key in data:
                add(label, data[key])

    def table(name, headers, rows):
        sections[name] = (
            tuple(headers),
            [tuple(display(value) for value in row) for row in rows],
        )

    data = result

    if "relative_path" in data and "status" in data:
        fields(
            data,
            {
                "relative_path": "Document",
                "status": "Batch outcome",
                "published": "Published",
                "reason": "Reason",
                "error": "Error",
                "report_error": "Report error",
            },
        )

        data = data.get("result")

        if data is None:
            return sections

        if not isinstance(data, dict):
            raise ValueError("Invalid nested report.")

    fields(
        data,
        {
            "source": "Source",
            "converted": "Converted document",
            "output": "Output",
            "profile": "Profile",
            "scope": "Scope",
            "input_dir": "Input directory",
            "output_dir": "Output directory",
            "report_dir": "Report directory",
            "reference": "Reference",
            "summary_path": "Summary report",
            "duration_seconds": "Seconds",
        },
    )

    if "top_level_tables" in data:
        fields(data, INVENTORY)

        table(
            "Tables",
            ("Number", "Classification", "Rows", "Review", "Reason"),
            (
                (
                    item.get("number"),
                    item["classification"].get("kind"),
                    item.get("rows"),
                    item["classification"].get("requires_review"),
                    item["classification"].get("reason"),
                )
                for item in data.get("tables", [])
            ),
        )

        drawings = data.get("drawing_properties", [])

        if "drawing_properties" in data:
            add(
                "Drawings with descriptions",
                sum(bool((item.get("description") or "").strip()) for item in drawings),
            )

        table(
            "Drawing descriptions",
            ("ID", "Name", "Title", "Description"),
            (
                (
                    item.get("id"),
                    item.get("name"),
                    item.get("title"),
                    item.get("description"),
                )
                for item in drawings
            ),
        )

        return sections

    if "documents" in data and "counts" in data:
        fields(
            data,
            {
                "dry_run": "Dry run",
                "recursive": "Recursive",
                "discovered": "Discovered",
                "processed": "Processed",
                "remaining": "Remaining",
                "cancelled": "Cancelled",
            },
        )

        for key, value in data["counts"].items():
            add(key, value)

        table(
            "Documents",
            ("Document", "Outcome", "Validation", "Published", "Details"),
            (
                (
                    item.get("relative_path"),
                    item.get("status"),
                    item.get("validation_status"),
                    item.get("published"),
                    "; ".join(
                        display(item[key])
                        for key in (
                            "reason",
                            "error",
                            "report_error",
                            "validation_counts",
                        )
                        if key in item
                    ),
                )
                for item in data["documents"]
            ),
        )

        return sections

    validation = data.get("validation")

    if "conversion" in data:
        table(
            "Transformations",
            ("Property", "Value"),
            (
                (key.replace("_", " ").capitalize(), value)
                for key, value in data["conversion"].items()
            ),
        )

    elif "checks" in data:
        validation = data

    elif "profile" in data and "tables" in data and validation is None:
        add("Operation", "Preflight only — not converted or validated")
        add("Selected tables", data["tables"])

        table(
            "Options",
            ("Transformation", "Enabled"),
            (
                (key.replace("_", " "), value)
                for key, value in data.get("conversion_options", {}).items()
            ),
        )

    elif not isinstance(validation, dict):
        raise ValueError("Unrecognized report structure.")

    if "sections" in data:
        table(
            "Sections",
            ("Order", "Heading"),
            enumerate(data["sections"], 1),
        )

    if isinstance(validation, dict):
        fields(
            validation,
            {
                "status": "Validation status",
                "integrity_passed": "Integrity passed",
            },
        )

        for key, value in validation.get("counts", {}).items():
            add(key, value)

        table(
            "Integrity checks",
            ("Check", "Status", "Detail"),
            (
                (
                    item.get("name"),
                    item.get("status"),
                    item.get("detail"),
                )
                for item in validation.get("checks", [])
            ),
        )

        alt = validation.get("alt_text", {})

        fields(
            alt,
            {
                "described": "Described drawings",
                "declared_decorative": "Declared decorative",
            },
        )

        if "missing_description_candidates" in alt:
            candidates = alt["missing_description_candidates"]

            add("Description review candidates", len(candidates))

            table(
                "Alt-text candidates",
                ("Type", "ID", "Name"),
                (
                    (
                        item.get("type"),
                        item.get("id"),
                        item.get("name"),
                    )
                    for item in candidates
                ),
            )

    return sections


def load_report(path):
    path = Path(path)

    if path.suffix.lower() != ".json":
        raise ValueError("Select a JSON report.")

    data = json.loads(path.read_text(encoding="utf-8"))

    build_sections(data)

    return data


def save_report(path, result):
    path = Path(path)

    if path.suffix.lower() != ".json":
        raise ValueError("Report filename must end in .json.")

    build_sections(result)

    if os.path.lexists(path):
        raise FileExistsError(f"Report already exists: {path}")

    with TemporaryDirectory(
        prefix=".ada-report-",
        dir=path.parent,
    ) as directory:
        staged = Path(directory) / "report.json"

        staged.write_text(
            json.dumps(
                result,
                indent=2,
                ensure_ascii=False,
                default=str,
            )
            + "\n",
            encoding="utf-8",
        )

        os.link(staged, path)
