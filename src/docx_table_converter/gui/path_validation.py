"""Read-only filesystem checks for GUI operation forms."""

import os
from dataclasses import dataclass
from itertools import combinations
from pathlib import Path

FIELDS = {
    "single": {
        "source": "docx",
        "reference": "docx",
        "output": "output",
    },
    "batch": {
        "input_dir": "directory",
        "reference": "docx",
        "output_dir": "destination",
        "report_dir": "destination",
    },
    "analyze": {
        "source": "docx",
    },
    "validate": {
        "source": "docx",
        "converted": "docx",
    },
}


@dataclass(frozen=True)
class Feedback:
    level: str
    message: str

    @property
    def blocks_run(self):
        return self.level in ("error", "warning")

    @property
    def blocks_dry_run(self):
        return self.level == "error"


def check_path(value, kind):
    if not value.strip():
        return Feedback("error", "Required path."), None

    try:
        path = Path(value.strip()).expanduser().absolute()

        if "\x00" in str(path):
            raise ValueError("Invalid path character.")

        resolved = path.resolve()

        if kind in ("docx", "output") and path.suffix.lower() != ".docx":
            return (
                Feedback(
                    "error",
                    "Choose a .docx file.",
                ),
                None,
            )

        if kind == "docx":
            if not path.is_file():
                return (
                    Feedback(
                        "error",
                        "DOCX file does not exist or is not a file.",
                    ),
                    None,
                )

            return (
                Feedback(
                    "valid",
                    "DOCX file exists.",
                ),
                resolved,
            )

        if kind == "directory":
            if not path.is_dir():
                return (
                    Feedback(
                        "error",
                        "Input must be an existing directory.",
                    ),
                    None,
                )

            return (
                Feedback(
                    "valid",
                    "Directory exists.",
                ),
                resolved,
            )

        if kind == "output":
            if os.path.lexists(path):
                if not path.is_file():
                    return (
                        Feedback(
                            "error",
                            "Output path is not an available file path.",
                        ),
                        None,
                    )

                return (
                    Feedback(
                        "warning",
                        "Output already exists. " "Choose a different output directory.",
                    ),
                    resolved,
                )

            if not path.parent.is_dir():
                return (
                    Feedback(
                        "warning",
                        "Output parent must exist before conversion.",
                    ),
                    resolved,
                )

            return (
                Feedback(
                    "valid",
                    "Output filename is available.",
                ),
                resolved,
            )

        if kind == "destination":
            if path.is_dir():
                return (
                    Feedback(
                        "valid",
                        "Directory exists. " "Existing outputs or reports are skipped.",
                    ),
                    resolved,
                )

            if os.path.lexists(path):
                return (
                    Feedback(
                        "error",
                        "Destination must be a directory.",
                    ),
                    None,
                )

            for parent in path.parents:
                if os.path.lexists(parent) and not parent.is_dir():
                    return (
                        Feedback(
                            "error",
                            "A parent path is not a directory.",
                        ),
                        None,
                    )

            return (
                Feedback(
                    "info",
                    "Directory will be created when needed.",
                ),
                resolved,
            )

        raise ValueError(f"Unsupported path kind: {kind}")

    except (OSError, RuntimeError, ValueError) as exc:
        return (
            Feedback(
                "error",
                f"Invalid path: {exc}",
            ),
            None,
        )


def inspect_paths(mode, values):
    feedback = {}
    resolved = {}

    for name, kind in FIELDS[mode].items():
        feedback[name], path = check_path(
            values.get(name, ""),
            kind,
        )

        if path is not None:
            resolved[name] = path

    if mode == "single" and "source" in resolved and "output" in resolved:
        # Compare user-visible names, not resolved symlink target names.
        source_name = Path(values["source"].strip()).name
        output_name = Path(values["output"].strip()).name
        if output_name != source_name:
            feedback["output"] = Feedback("error", "Output filename must exactly match the source. Browse to a different output directory.")

    if mode == "batch":
        conflicts = {}

        names = (
            "input_dir",
            "output_dir",
            "report_dir",
        )

        for first, second in combinations(names, 2):
            if first not in resolved or second not in resolved:
                continue

            a = resolved[first]
            b = resolved[second]

            if a == b or a in b.parents or b in a.parents:
                conflicts.setdefault(first, []).append(second)
                conflicts.setdefault(second, []).append(first)

        for name, others in conflicts.items():
            labels = ", ".join(other.replace("_dir", " directory") for other in others)

            feedback[name] = Feedback(
                "error",
                f"Must not overlap with {labels}.",
            )

    return feedback
