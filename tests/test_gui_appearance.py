import os

import pytest

pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6.QtCore import QByteArray, QSettings, Qt
from PySide6.QtGui import QFontDatabase, QPalette
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from docx_table_converter.gui import app
from docx_table_converter.gui.appearance import (
    FEEDBACK_COLORS,
    apply_appearance,
    build_palette,
)


@pytest.fixture(scope="session")
def application():
    instance = QApplication.instance()

    if instance is None:
        instance = QApplication([])

    return instance


@pytest.fixture(autouse=True)
def reset_appearance(application):
    apply_appearance(application, "system")

    yield

    apply_appearance(application, "system")


def store(path):
    settings = QSettings(
        str(path),
        QSettings.Format.IniFormat,
    )

    settings.setFallbacksEnabled(False)

    return settings


@pytest.fixture
def window(application, tmp_path):
    instance = app.MainWindow(
        settings=store(tmp_path / "preferences.ini"),
    )

    yield instance

    instance.close()


def analyze_page(window):
    return next(
        window.tabs.widget(index)
        for index in range(window.tabs.count())
        if window.tabs.widget(index).mode == "analyze"
    )


def luminance(color):
    channels = [
        color.redF(),
        color.greenF(),
        color.blueF(),
    ]

    linear = [
        value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4
        for value in channels
    ]

    return sum(
        weight * value
        for weight, value in zip(
            (0.2126, 0.7152, 0.0722),
            linear,
        )
    )


def contrast(first, second):
    dark, light = sorted(
        [
            luminance(first),
            luminance(second),
        ]
    )

    return (light + 0.05) / (dark + 0.05)


@pytest.mark.parametrize("mode", ["light", "dark"])
def test_palette_contrast(mode):
    from PySide6.QtGui import QColor

    palette = build_palette(mode)

    roles = QPalette.ColorRole
    group = QPalette.ColorGroup.Active

    pairs = (
        (roles.WindowText, roles.Window),
        (roles.Text, roles.Base),
        (roles.Text, roles.AlternateBase),
        (roles.ButtonText, roles.Button),
        (roles.HighlightedText, roles.Highlight),
        (roles.ToolTipText, roles.ToolTipBase),
    )

    for foreground, background in pairs:
        assert (
            contrast(
                palette.color(group, foreground),
                palette.color(group, background),
            )
            >= 4.5
        )

    background = palette.color(
        group,
        roles.Window,
    )

    for value in FEEDBACK_COLORS[mode].values():
        assert (
            contrast(
                QColor(value),
                background,
            )
            >= 4.5
        )


def test_theme_switching(window, application):
    original_style = application.style().objectName()

    controller = window.appearance

    assert controller.mode == "system"
    assert controller.actions["system"].isChecked()

    page = analyze_page(window)

    page.fields["source"].setText("missing.docx")

    label = page.path_feedback.labels["source"]

    for mode in ("dark", "light"):
        controller.actions[mode].trigger()

        assert controller.mode == mode
        assert controller.actions[mode].isChecked()

        assert application.style().objectName().lower() == "fusion"

        assert (
            label.palette()
            .color(
                QPalette.ColorGroup.Active,
                QPalette.ColorRole.WindowText,
            )
            .name()
            == FEEDBACK_COLORS[mode]["error"]
        )

    controller.actions["system"].trigger()

    assert controller.mode == "system"

    assert application.style().objectName() == original_style

    assert not label.testAttribute(Qt.WidgetAttribute.WA_SetPalette)


def test_appearance_roundtrip(
    application,
    tmp_path,
):
    path = tmp_path / "appearance.ini"

    first = app.MainWindow(
        settings=store(path),
    )

    try:
        first.resize(1000, 850)
        first.show()

        application.processEvents()

        first.appearance.select("dark")

        first.workspace.setSizes([500, 300])

        application.processEvents()

        before = first.workspace.sizes()

        assert first.close()

        saved = store(path)

        assert saved.value("appearance/mode") == "dark"

        assert isinstance(
            saved.value("window/splitter"),
            QByteArray,
        )

        second = app.MainWindow(settings=saved)

        try:
            second.show()

            application.processEvents()

            after = second.workspace.sizes()

            assert second.appearance.mode == "dark"

            assert abs(before[0] / sum(before) - after[0] / sum(after)) < 0.15

            assert not second.workspace.childrenCollapsible()

        finally:
            second.close()

    finally:
        first.close()


def test_invalid_appearance_settings(
    application,
    tmp_path,
):
    settings = store(tmp_path / "invalid.ini")

    settings.setValue(
        "appearance/mode",
        "unsupported-theme",
    )

    settings.setValue(
        "window/splitter",
        "invalid-state",
    )

    window = app.MainWindow(settings=settings)

    try:
        assert window.appearance.mode == "system"

        assert window.workspace.orientation() == Qt.Orientation.Vertical

        assert not window.workspace.childrenCollapsible()

    finally:
        window.close()


def test_neutral_required_feedback(window):
    page = analyze_page(window)

    edit = page.fields["source"]
    feedback = page.path_feedback
    label = feedback.labels["source"]

    assert label.text().startswith("Required:")
    assert not label.font().bold()
    assert not feedback.run_button.isEnabled()

    QTest.keyClicks(edit, "missing.docx")

    assert label.text().startswith("Error:")
    assert label.font().bold()

    edit.selectAll()

    QTest.keyClick(
        edit,
        Qt.Key.Key_Backspace,
    )

    assert label.text().startswith("Error:")
    assert not feedback.run_button.isEnabled()


def test_keyboard_workspace_actions(
    window,
    application,
):
    window.resize(1000, 850)
    window.show()

    application.processEvents()

    window.workspace.setSizes([350, 450])

    before = window.workspace.sizes()[0]

    window.appearance.expand_operations.trigger()

    expanded = window.workspace.sizes()[0]

    assert expanded > before

    window.appearance.expand_results.trigger()

    assert window.workspace.sizes()[0] < expanded

    window.appearance.reset_panels.trigger()

    assert all(size > 0 for size in window.workspace.sizes())

    assert window.workspace.handleWidth() == 12


def test_raw_json_font(window):
    expected = QFontDatabase.systemFont(QFontDatabase.SystemFont.FixedFont)

    assert window.result_view.raw.font().family() == expected.family()

    assert window.result_view.raw.isReadOnly()
