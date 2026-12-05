"""Unified command-line entry point for DOCX remediation."""

import argparse
import sys
from importlib import import_module


PROGRAM = "docx-table-converter"

COMMANDS = {
    "analyze": (
        "analyze_cli",
        "Inspect a DOCX without modifying it.",
    ),
    "convert": (
        "converter",
        "Convert supported document tables.",
    ),
    "validate": (
        "validator",
        "Verify original-to-converted preservation.",
    ),
    "batch": (
        "batch",
        "Convert and validate a directory of DOCX documents.",
    ),
    "gui": (
        "gui",
        "Launch the ADA desktop application.",
    ),
}


def main(argv=None):
    args = list(
        sys.argv[1:]
        if argv is None
        else argv
    )

    parser = argparse.ArgumentParser(
        prog=PROGRAM,
        description=__doc__,
        usage=(
            "%(prog)s {"
            + ",".join(COMMANDS)
            + "} ..."
        ),
        epilog=(
            "Use '<command> --help' "
            "for command-specific options."
        ),
    )

    parser.add_argument(
        "command",
        choices=COMMANDS,
        help="; ".join(
            f"{name}: {description}"
            for name, (_, description)
            in COMMANDS.items()
        ),
    )

    if not args:
        parser.print_help(sys.stderr)
        return 2

    if args[0] in ("-h", "--help"):
        parser.print_help()
        return 0

    if args[0] in COMMANDS:
        command = args.pop(0)

    elif (
        args[0].lower().endswith(".docx")
        or args[0] in ("--json", "--")
    ):
        command = "analyze"

    else:
        parser.error(
            f"unknown command: {args[0]}"
        )

    module, _ = COMMANDS[command]

    handler = import_module(
        f".{module}",
        __package__,
    )

    return handler.main(
        args,
        prog=f"{PROGRAM} {command}",
    )
