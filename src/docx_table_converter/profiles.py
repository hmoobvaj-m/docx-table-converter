"""Conservative, reusable conversion profiles."""

import os
import re
from dataclasses import dataclass
from pathlib import Path
from tempfile import TemporaryDirectory

from .classifier import classify_table
from .constants import DOCUMENT_PART, NS, w_tag
from .package import DocxPackage


PROFILE_NAME = "sap-case-study"


class ProfileValidationError(ValueError):
    """A staged conversion failed independent verification."""


@dataclass(frozen=True)
class ConversionPlan:
    profile: str
    tables: tuple[int, ...]
    sections: tuple[str, ...]
    mixed_overview: bool = False

    def conversion_options(self):
        return {
            "normalize_cover_layout": True,
            "normalize_pagination_layout": True,
            "normalize_list_formatting": True,
            "normalize_multiline": True,
            "normalize_section_layout": True,
            "update_toc": True,
        }

    def validation_options(self):
        return {
            "sap_cover": True,
            "sap_toc": True,
            **({"sap_overview": True} if self.mixed_overview else {}),
        }


def heading(table):
    paragraphs = table.xpath(
        ".//w:p[w:pPr/w:pStyle[@w:val='Heading1']]",
        namespaces=NS,
    )

    if len(paragraphs) != 1:
        raise ValueError(
            "Expected one section heading per table."
        )

    return " ".join(
        "".join(
            paragraphs[0].xpath(
                ".//w:t/text()",
                namespaces=NS,
            )
        ).split()
    )


def plan_profile(source, profile=PROFILE_NAME):
    if profile != PROFILE_NAME:
        raise ValueError(
            f"Unsupported conversion profile: {profile}"
        )

    with DocxPackage(source) as package:
        body = package.xml(
            DOCUMENT_PART
        ).find(w_tag("body"))

        if body is None:
            raise ValueError(
                "Missing document body."
            )

        tables = body.findall(w_tag("tbl"))

        if len(tables) != len(
            body.xpath(
                ".//w:tbl",
                namespaces=NS,
            )
        ):
            raise ValueError(
                "Nested or non-top-level tables "
                "require manual review."
            )

        if len(tables) < 4:
            raise ValueError(
                "Expected cover, overview, "
                "steps and challenge."
            )

        kinds = tuple(classify_table(table)["kind"] for table in tables)
        mixed = kinds[1] == "SAP_MIXED_OVERVIEW_TOC_LAYOUT"
        wrapped_toc = not mixed and kinds[2] == "SAP_TOC_LAYOUT"
        step_start = 3 if wrapped_toc else 2

        if len(tables) <= step_start + 1:
            raise ValueError("Expected at least one instructional step.")

        expected = (
            "SAP_COVER_PAGE",
            "SAP_MIXED_OVERVIEW_TOC_LAYOUT" if mixed else "SAP_SECTION_LAYOUT",
            *(("SAP_TOC_LAYOUT",) if wrapped_toc else ()),
            *("SAP_INSTRUCTIONAL_LAYOUT" for _ in tables[step_start:-1]),
            "SAP_SECTION_LAYOUT",
        )

        for index, (actual, kind) in enumerate(zip(kinds, expected), 1):
            if actual != kind:
                raise ValueError(
                    f"Table {index}: expected "
                    f"{kind}, found {actual}."
                )

        # A TOC wrapper is selected for conversion, but is not a section
        # heading or an instructional step in the public plan.
        sections = (heading(tables[1]),) + tuple(
            heading(table) for table in tables[step_start:]
        )

        if (
            sections[0].casefold()
            != "process overview"
            or not re.fullmatch(
                r"(?:\w+\s+)*Challenge",
                sections[-1],
                re.I,
            )
        ):
            raise ValueError(
                "Unexpected overview or challenge heading."
            )

        for number, title in enumerate(
            sections[1:-1],
            1,
        ):
            if not re.fullmatch(
                rf"Step\s+{number}\s*:\s*.+",
                title,
                re.I,
            ):
                raise ValueError(
                    f"Expected Step {number}, "
                    f"found {title!r}."
                )

        return ConversionPlan(
            profile,
            tuple(range(1, len(tables) + 1)),
            sections,
            mixed_overview=mixed,
        )


def run_profile(
    source,
    reference,
    output,
    *,
    profile=PROFILE_NAME,
):
    from .converter import convert
    from .validator import validate

    source, reference, output = map(
        Path,
        (source, reference, output),
    )

    if output.suffix.lower() != ".docx":
        raise ValueError(
            "Output must have a .docx extension."
        )

    if os.path.lexists(output):
        raise FileExistsError(
            f"Output already exists: {output}"
        )

    plan = plan_profile(source, profile)

    with TemporaryDirectory(
        prefix=".ada-",
        dir=output.parent,
    ) as directory:
        staged = (
            Path(directory) / "converted.docx"
        )

        conversion = convert(
            source,
            reference,
            staged,
            list(plan.tables),
            **plan.conversion_options(),
        )

        validation = validate(
            source,
            staged,
            **plan.validation_options(),
        )

        if (
            not validation["integrity_passed"]
            or validation["counts"]["FAIL"]
        ):
            failures = [
                check["name"]
                for check in validation["checks"]
                if check["status"] == "FAIL"
            ]

            raise ProfileValidationError(
                "Independent validation failed: "
                + ", ".join(failures)
            )

        # Publish atomically without replacing an existing file.
        os.link(staged, output)

    return {
        "profile": plan.profile,
        "tables": list(plan.tables),
        "sections": list(plan.sections),
        "output": str(output),
        "conversion": {
            **conversion,
            "output": str(output),
        },
        "validation": {
            **validation,
            "converted": str(output),
        },
    }
