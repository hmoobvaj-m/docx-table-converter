"""Shared filesystem location handling for native Qt dialogs."""

from pathlib import Path


def initial_directory(value="", *, fallback="."):
    """Return the nearest existing directory for a dialog."""
    for location in (value, fallback, "."):
        text = str(location).strip()

        if not text or "\x00" in text:
            continue

        try:
            candidate = Path(text).expanduser().absolute()

            for directory in (candidate, *candidate.parents):
                if directory.is_dir():
                    return str(directory)

        except (OSError, RuntimeError, ValueError):
            continue

    return str(Path.cwd())


def choose_directory(parent, title, start):
    """Select a directory using the platform file dialog."""
    from PySide6.QtWidgets import QFileDialog

    return QFileDialog.getExistingDirectory(
        parent,
        title,
        initial_directory(start),
    )


def choose_open_file(parent, title, start, name_filter):
    """Select an existing file using the platform file dialog."""
    from PySide6.QtWidgets import QFileDialog

    return QFileDialog.getOpenFileName(
        parent,
        title,
        initial_directory(start),
        name_filter,
    )


def choose_save_file(parent, title, start, name_filter):
    """Select a destination for saving a file."""
    from PySide6.QtWidgets import QFileDialog

    destination = Path(start)
    directory = Path(initial_directory(destination.parent))

    return QFileDialog.getSaveFileName(
        parent,
        title,
        str(directory / destination.name),
        name_filter,
    )
