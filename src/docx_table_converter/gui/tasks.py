"""Framework-independent GUI operations."""

from pathlib import Path

from ..analyzer import analyze
from ..batch import run_batch
from ..profiles import PROFILE_NAME, plan_profile, run_profile
from ..validator import validate


REQUIRED_PATHS = {
    "single": ("source", "reference", "output"),
    "batch": ("input_dir", "reference", "output_dir", "report_dir"),
    "analyze": ("source",),
    "validate": ("source", "converted"),
}


def execute(mode, values, *, dry_run=False, recursive=False):
    if mode not in REQUIRED_PATHS:
        raise ValueError(f"Unsupported operation: {mode}")

    paths = {}

    for name in REQUIRED_PATHS[mode]:
        value = values.get(name, "").strip()

        if not value:
            raise ValueError(
                f"Missing {name.replace('_', ' ')}."
            )

        paths[name] = Path(value).expanduser().absolute()

    if mode in ("analyze", "validate"):
        for name, path in paths.items():
            if not path.is_file() or path.suffix.lower() != ".docx":
                raise ValueError(f"Invalid {name} DOCX: {path}")

        if mode == "analyze":
            result = analyze(paths["source"])

            return (
                "Analysis complete — source document unchanged.",
                result,
            )

        result = validate(
            paths["source"],
            paths["converted"],
            sap_cover=values.get("sap_cover", False) is True,
            sap_toc=values.get("sap_toc", False) is True,
        )

        counts = result["counts"]

        return (
            f"Validation: {result['status']} — "
            f"{counts['PASS']} passed, {counts['FAIL']} failed, "
            f"{counts['REVIEW']} require review.",
            result,
        )

    if not paths["reference"].is_file():
        raise ValueError("Reference document does not exist.")

    if mode == "single":
        if dry_run:
            plan = plan_profile(paths["source"], PROFILE_NAME)

            return "Preflight passed; no files written.", {
                "profile": plan.profile,
                "tables": list(plan.tables),
                "sections": list(plan.sections),
                "conversion_options": plan.conversion_options(),
            }

        result = run_profile(**paths, profile=PROFILE_NAME)

        status = result["validation"]["status"]

        return f"Published — validation: {status}", result

    result = run_batch(
        **paths,
        profile=PROFILE_NAME,
        recursive=recursive,
        dry_run=dry_run,
    )

    message = (
        f"{'Dry run' if dry_run else 'Batch'}: "
        + ", ".join(
            f"{key.lower()} {value}"
            for key, value in result["counts"].items()
        )
    )

    return message, result
