"""Optional graphical application entry point."""

import argparse


def main(argv=None, *, prog=None):
    parser = argparse.ArgumentParser(
        prog=prog,
        description="Launch the ADA desktop application.",
    )

    parser.parse_args(argv)

    try:
        from .app import launch

    except ModuleNotFoundError as exc:
        if exc.name != "PySide6":
            raise

        parser.exit(
            2,
            "Install the GUI extra: uv sync --extra gui\n",
        )

    return launch()
