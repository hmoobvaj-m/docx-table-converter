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


def execute(
    mode,
    values,
    *,
    dry_run=False,
    recursive=False,
    on_progress=None,
    cancel_requested=None,
):
    if mode not in REQUIRED_PATHS:
        raise ValueError(f"Unsupported operation: {mode}")

    paths = {}

    for name in REQUIRED_PATHS[mode]:
        value = values.get(name, "").strip()

        if not value:
            raise ValueError(f"Missing {name.replace('_', ' ')}.")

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
            sap_overview=values.get("sap_overview", False) is True,
            sap_records=values.get("sap_records", False) is True,
            sap_story=values.get("sap_story", False) is True,
            sap_presentation=values.get("sap_presentation", False) is True,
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
        if paths["output"].name != paths["source"].name:
            raise ValueError("Output filename must exactly match the original document. Choose a different output directory.")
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

    options = {
        "profile": PROFILE_NAME,
        "recursive": recursive,
        "dry_run": dry_run,
    }

    if on_progress is not None:
        options["on_progress"] = on_progress

    if cancel_requested is not None:
        options["cancel_requested"] = cancel_requested

    result = run_batch(
        **paths,
        **options,
    )

    operation = "Dry run" if dry_run else "Batch"

    counts = ", ".join(
        f"{key.lower()} {value}" for key, value in result["counts"].items()
    )

    if result.get("cancelled", False):
        message = (
            f"{operation} cancelled — "
            f"{result['processed']} of "
            f"{result['discovered']} processed, "
            f"{result['remaining']} remaining. "
            f"{counts}."
        )

    else:
        message = f"{operation}: {counts}"

    return message, result
