"""Persistent desktop preferences with an explicit storage allowlist."""

from pathlib import Path

from PySide6.QtCore import QByteArray, QSettings, Qt


from .layout import reset_panel_sizes


ORGANIZATION = "ADA"
APPLICATION = "DocumentConverter"

PERSISTED_FIELDS = {
    "single": (
        "reference",
    ),
    "batch": (
        "reference",
        "input_dir",
        "output_dir",
        "report_dir",
    ),
}


def create_settings():
    settings = QSettings(
        ORGANIZATION,
        APPLICATION,
    )

    settings.setFallbacksEnabled(False)

    return settings


def absolute_path(value):
    value = value.strip()

    if not value:
        return ""

    return str(
        Path(value)
        .expanduser()
        .absolute()
    )


def read_bool(settings, key, default=False):
    value = settings.value(key, default)

    if isinstance(value, bool):
        return value

    if isinstance(value, str):
        normalized = value.strip().lower()

        if normalized in ("true", "1"):
            return True

        if normalized in ("false", "0"):
            return False

    return default


def restore_preferences(window, settings):
    geometry = settings.value("window/geometry")

    if isinstance(geometry, QByteArray):
        if not geometry.isEmpty():
            window.restoreGeometry(geometry)

    splitter_state = settings.value("window/splitter")

    if isinstance(splitter_state, QByteArray):
        if not splitter_state.isEmpty():
            if not window.workspace.restoreState(splitter_state):
                reset_panel_sizes(window.workspace)

    window.workspace.setOrientation(
        Qt.Orientation.Vertical
    )

    window.workspace.setChildrenCollapsible(False)
    window.workspace.setHandleWidth(12)

    active_mode = settings.value("window/active_mode")

    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        for name in PERSISTED_FIELDS.get(page.mode, ()):
            key = f"workspace/{page.mode}/{name}"

            value = settings.value(key)

            if (
                isinstance(value, str)
                and "\x00" not in value
            ):
                page.fields[name].setText(value)

        if page.mode == "batch":
            page.recursive.setChecked(
                read_bool(
                    settings,
                    "workspace/batch/recursive",
                )
            )

        if page.mode == active_mode:
            window.tabs.setCurrentIndex(index)


def save_preferences(window, settings):
    settings.setValue(
        "window/geometry",
        window.saveGeometry(),
    )

    current = window.tabs.currentWidget()

    if current is not None:
        settings.setValue(
            "window/active_mode",
            current.mode,
        )

    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        for name in PERSISTED_FIELDS.get(page.mode, ()):
            key = f"workspace/{page.mode}/{name}"

            value = page.fields[name].text()

            try:
                value = absolute_path(value)

            except (OSError, RuntimeError, ValueError):
                continue

            if "\x00" not in value:
                settings.setValue(key, value)

        if page.mode == "batch":
            settings.setValue(
                "workspace/batch/recursive",
                page.recursive.isChecked(),
            )

    settings.setValue(
        "appearance/mode",
        window.appearance.mode,
    )

    settings.setValue(
        "window/splitter",
        window.workspace.saveState(),
    )

    settings.sync()

    if settings.status() != QSettings.Status.NoError:
        raise OSError(
            f"Unable to save application preferences: "
            f"{settings.fileName()}"
        )
