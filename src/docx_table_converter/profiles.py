"""Conservative, reusable conversion profiles."""

import os
import re
from dataclasses import dataclass
from pathlib import Path
from tempfile import TemporaryDirectory

from .classifier import classify_table
from .constants import DOCUMENT_PART, NS, w_tag
from .package import DocxPackage
from .remaining_layouts import STORY_HEADINGS, CHALLENGE_PATTERN, nested_group, classify_extended
from .navigation import repair_pp_cache


PROFILE_NAME = "sap-case-study"


class ProfileValidationError(ValueError):
    """A staged conversion failed independent verification."""


@dataclass(frozen=True)
class ConversionPlan:
    profile: str
    tables: tuple[int, ...]
    sections: tuple[str, ...]
    mixed_overview: bool = False
    story: bool = False
    records: bool = False

    def conversion_options(self):
        return {
            "normalize_cover_layout": True,
            "normalize_pagination_layout": True,
            "normalize_list_formatting": True,
            "normalize_multiline": True,
            "normalize_section_layout": True,
            "normalize_presentation_layout": True,
            "update_toc": not self.story,
        }

    def validation_options(self):
        return {
            "sap_cover": True,
            "sap_presentation": True,
            "sap_toc": not self.story,
            **({"sap_story": True} if self.story else {}),
            **({"sap_records": True} if self.records else {}),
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

        recognized_nested = {
            group.headers[0].getparent().getparent().getparent()
            for table in tables if (group := nested_group(table)) is not None
        }
        all_tables = set(body.xpath(".//w:tbl", namespaces=NS))
        if all_tables != set(tables) | recognized_nested:
            raise ValueError("Nested or non-top-level tables require manual review.")

        if len(tables) < 4:
            raise ValueError(
                "Expected cover, overview, "
                "steps and challenge."
            )

        kinds = tuple(classify_table(table)["kind"] for table in tables)
        # The story has no TOC; its seven named narrative sections are not
        # numbered case-study steps. Dispatch by verified structure, not name.
        if (len(tables) == 8 and kinds == ("SAP_COVER_PAGE",) + ("SAP_INSTRUCTIONAL_LAYOUT",) * 7
                and tuple(heading(table) for table in tables[1:]) == STORY_HEADINGS):
            from .sap_layout import cover_content_cells, story_cover
            cells = cover_content_cells(tables[0].find(w_tag("tr")).findall(w_tag("tc")))
            if cells is None or not story_cover(cells) or body.xpath(
                ".//w:instrText[contains(., 'TOC ')] | .//w:fldSimple[contains(@w:instr, 'TOC ')]", namespaces=NS
            ):
                raise ValueError("Unsupported Global Bike Story cover or TOC.")
            return ConversionPlan(profile, tuple(range(1, len(tables) + 1)), STORY_HEADINGS, story=True)

        all_selected = tuple(range(1, len(tables) + 1))
        if "SAP_EMPTY_HEADING_LAYOUT" in kinds:
            # Exactly one observed PP empty header between Steps 4 and 5.
            if (len(tables) != 19 or kinds.count("SAP_EMPTY_HEADING_LAYOUT") != 1
                    or kinds[6] != "SAP_EMPTY_HEADING_LAYOUT"
                    or heading(tables[-1]) != "PP Challenge"
                    or not heading(tables[5]).startswith("Step 4:")
                    or not heading(tables[7]).startswith("Step 5:")):
                raise ValueError("Unexpected empty section layout.")
            # Validate the source navigation repair preconditions read-only.
            repair_pp_cache(body)
            tables = [table for i, table in enumerate(tables) if i != 6]
            kinds = tuple(kind for kind in kinds if kind != "SAP_EMPTY_HEADING_LAYOUT")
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
                CHALLENGE_PATTERN,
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
            all_selected,
            sections,
            mixed_overview=mixed,
            records=bool(recognized_nested),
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
