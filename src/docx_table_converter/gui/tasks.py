"""Framework-independent GUI operations."""

from pathlib import Path

from ..batch import run_batch
from ..profiles import PROFILE_NAME, plan_profile, run_profile


def execute(
    mode,
    values,
    *,
    dry_run=False,
    recursive=False,
):
    if mode not in ("single", "batch"):
        raise ValueError(
            f"Unsupported operation: {mode}"
        )

    required = (
        ("source", "reference", "output")
        if mode == "single"
        else (
            "input_dir",
            "reference",
            "output_dir",
            "report_dir",
        )
    )

    paths = {}

    for name in required:
        value = values.get(name, "").strip()

        if not value:
            raise ValueError(
                f"Missing {name.replace('_', ' ')}."
            )

        paths[name] = (
            Path(value)
            .expanduser()
            .absolute()
        )

    if not paths["reference"].is_file():
        raise ValueError(
            "Reference document does not exist."
        )

    if mode == "single":
        if dry_run:
            plan = plan_profile(
                paths["source"],
                PROFILE_NAME,
            )

            return "Preflight passed; no files written.", {
                "profile": plan.profile,
                "tables": list(plan.tables),
                "sections": list(plan.sections),
                "conversion_options": (
                    plan.conversion_options()
                ),
            }

        result = run_profile(
            **paths,
            profile=PROFILE_NAME,
        )

        status = result["validation"]["status"]

        return (
            f"Published — validation: {status}",
            result,
        )

    result = run_batch(
        **paths,
        profile=PROFILE_NAME,
        recursive=recursive,
        dry_run=dry_run,
    )

    counts = result["counts"]

    message = (
        f"{'Dry run' if dry_run else 'Batch'}: "
        + ", ".join(
            f"{key.lower()} {value}"
            for key, value in counts.items()
        )
    )

    return message, result
