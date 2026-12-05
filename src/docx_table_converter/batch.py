"""Sequential, non-overwriting batch conversion with JSON reporting."""

import argparse
import json
import os
from collections import Counter
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter
from uuid import uuid4

from .profiles import PROFILE_NAME, plan_profile, run_profile


def exists(path):
    return os.path.lexists(path)


def discover(root, reference, recursive):
    def raise_error(error):
        raise error

    files = []

    for directory, dirs, names in os.walk(
        root, onerror=raise_error
    ):
        dirs[:] = [
            d for d in dirs
            if not (Path(directory) / d).is_symlink()
        ]

        for name in names:
            path = Path(directory) / name

            if (
                path.suffix.lower() == ".docx"
                and not name.startswith("~$")
                and not path.is_symlink()
                and path.is_file()
                and not path.samefile(reference)
            ):
                files.append(path)

        if not recursive:
            break

    files.sort(
        key=lambda p: (
            p.relative_to(root).as_posix().casefold()
        )
    )

    keys = [
        p.relative_to(root).as_posix().casefold()
        for p in files
    ]

    if len(keys) != len(set(keys)):
        raise ValueError(
            "Case-insensitive filename collision "
            "in input directory."
        )

    return files


def safe_destination(root, relative):
    path = root / relative

    if path.resolve() != path:
        raise ValueError(
            f"Symlink destination is not permitted: {path}"
        )

    return path


def write_json(path, data):
    path.parent.mkdir(
        parents=True, exist_ok=True
    )

    with TemporaryDirectory(
        prefix=".ada-report-",
        dir=path.parent,
    ) as directory:
        staged = Path(directory) / "report.json"

        staged.write_text(
            json.dumps(
                data,
                indent=2,
                ensure_ascii=False,
            ) + "\n",
            encoding="utf-8",
        )

        os.link(staged, path)


def run_batch(
    input_dir,
    output_dir,
    reference,
    report_dir,
    *,
    profile=PROFILE_NAME,
    recursive=False,
    dry_run=False,
):
    started = perf_counter()

    root, output, reference, reports = (
        Path(p).resolve()
        for p in (
            input_dir,
            output_dir,
            reference,
            report_dir,
        )
    )

    if profile != PROFILE_NAME:
        raise ValueError(
            f"Unsupported conversion profile: {profile}"
        )

    if not root.is_dir():
        raise ValueError(
            f"Input directory does not exist: {root}"
        )

    if (
        not reference.is_file()
        or reference.suffix.lower() != ".docx"
    ):
        raise ValueError(
            f"Invalid reference DOCX path: {reference}"
        )

    for directory in (output, reports):
        if exists(directory) and not directory.is_dir():
            raise ValueError(
                f"Not a directory: {directory}"
            )

    roots = (root, output, reports)

    for i, a in enumerate(roots):
        for b in roots[i + 1:]:
            if (
                a == b
                or a in b.parents
                or b in a.parents
            ):
                raise ValueError(
                    "Input, output and report directories "
                    "must be separate and non-overlapping."
                )

    files = discover(
        root, reference, recursive
    )

    if not files:
        raise ValueError(
            "No eligible DOCX files found."
        )

    entries = []

    for source in files:
        t0 = perf_counter()

        relative = source.relative_to(root)

        dest = output / relative

        report = reports / relative.with_name(
            relative.name + ".json"
        )

        entry = {
            "source": str(source),
            "output": str(dest),
            "report": str(report),
            "relative_path": relative.as_posix(),
            "published": False,
        }

        attempted = False
        result = None

        try:
            safe_destination(
                output, relative
            )

            safe_destination(
                reports,
                report.relative_to(reports),
            )

            if exists(dest) or exists(report):
                entry.update(
                    status="SKIPPED",
                    reason=(
                        "Output or individual report "
                        "already exists."
                    ),
                )

            elif dry_run:
                plan = plan_profile(
                    source, profile
                )

                entry.update(
                    status="READY",
                    tables=list(plan.tables),
                    sections=list(plan.sections),
                )

            else:
                attempted = True

                dest.parent.mkdir(
                    parents=True,
                    exist_ok=True,
                )

                result = run_profile(
                    source,
                    reference,
                    dest,
                    profile=profile,
                )

                entry["published"] = True

                entry.update(
                    status="CONVERTED",
                    validation_status=(
                        result["validation"]["status"]
                    ),
                    validation_counts=(
                        result["validation"]["counts"]
                    ),
                )

        except Exception as exc:
            # Isolate document failures without intercepting
            # KeyboardInterrupt or SystemExit.
            entry.update(
                status="FAILED",
                error=f"{type(exc).__name__}: {exc}",
            )

        entry["duration_seconds"] = round(
            perf_counter() - t0,
            3,
        )

        if attempted:
            try:
                write_json(
                    report,
                    {
                        **entry,
                        "result": result,
                    },
                )

            except Exception as exc:
                entry.update(
                    status="FAILED",
                    report_error=(
                        f"{type(exc).__name__}: {exc}"
                    ),
                )

                # A verified document may already have been
                # published. Do not delete it.

        entries.append(entry)

    totals = Counter(
        e["status"] for e in entries
    )

    summary = {
        "profile": profile,
        "input_dir": str(root),
        "output_dir": str(output),
        "reference": str(reference),
        "report_dir": str(reports),
        "recursive": recursive,
        "dry_run": dry_run,
        "discovered": len(files),
        "counts": {
            key: totals[key]
            for key in (
                "READY",
                "CONVERTED",
                "FAILED",
                "SKIPPED",
            )
        },
        "duration_seconds": round(
            perf_counter() - started,
            3,
        ),
        "documents": entries,
        "summary_path": None,
    }

    if not dry_run:
        path = reports / (
            f"batch-{uuid4().hex}.json"
        )

        summary["summary_path"] = str(path)

        write_json(path, summary)

    return summary


def main(argv=None, *, prog=None):
    parser = argparse.ArgumentParser(
        prog=prog,
        description=__doc__,
    )

    parser.add_argument(
        "--input-dir",
        required=True,
        type=Path,
    )

    parser.add_argument(
        "--output-dir",
        required=True,
        type=Path,
    )

    parser.add_argument(
        "--reference",
        required=True,
        type=Path,
    )

    parser.add_argument(
        "--report-dir",
        required=True,
        type=Path,
    )

    parser.add_argument(
        "--profile",
        choices=(PROFILE_NAME,),
        required=True,
    )

    parser.add_argument(
        "--recursive",
        action="store_true",
    )

    parser.add_argument(
        "--dry-run",
        action="store_true",
    )

    args = parser.parse_args(argv)

    try:
        result = run_batch(**vars(args))

    except (
        OSError,
        ValueError,
        RuntimeError,
    ) as exc:
        parser.exit(
            2,
            f"Batch error: {exc}\n",
        )

    for entry in result["documents"]:
        print(
            f"{entry['status']:10} "
            f"{entry['relative_path']}"
        )

        for key in (
            "reason",
            "error",
            "report_error",
        ):
            if key in entry:
                print(f"           {entry[key]}")

    print(f"Discovered: {result['discovered']}")
    print(f"Results: {result['counts']}")

    print(
        f"Duration: "
        f"{result['duration_seconds']:.3f} seconds"
    )

    if result["summary_path"]:
        print(
            f"Summary: {result['summary_path']}"
        )

    else:
        print(
            "Dry run: no files written; "
            "eligibility is not a conversion guarantee."
        )

    return int(
        result["counts"]["FAILED"] > 0
    )


if __name__ == "__main__":
    raise SystemExit(main())
