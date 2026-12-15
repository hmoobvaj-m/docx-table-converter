import os

import pytest


pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6.QtCore import QByteArray, QSettings
from PySide6.QtWidgets import QApplication, QMessageBox

from docx_table_converter.gui import app
from docx_table_converter.gui.settings import (
    read_bool,
    save_preferences,
)


@pytest.fixture(scope="session")
def application():
    instance = QApplication.instance()

    if instance is None:
        instance = QApplication([])

    return instance


@pytest.fixture
def settings_path(tmp_path):
    return tmp_path / "preferences.ini"


def store(path):
    settings = QSettings(
        str(path),
        QSettings.Format.IniFormat,
    )

    settings.setFallbacksEnabled(False)

    return settings


def page(window, mode):
    for index in range(window.tabs.count()):
        candidate = window.tabs.widget(index)

        if candidate.mode == mode:
            return candidate

    raise AssertionError(
        f"Missing operation page: {mode}"
    )


def test_default_preferences(
    application,
    settings_path,
):
    window = app.MainWindow(
        settings=store(settings_path),
    )

    try:
        single = page(window, "single")
        batch = page(window, "batch")
        validate = page(window, "validate")

        assert single.fields["source"].text() == ""
        assert single.fields["output"].text() == ""

        assert (
            single.fields["reference"].text()
            == str(app.REFERENCE)
        )

        assert (
            batch.fields["input_dir"].text()
            == "input"
        )

        assert not batch.recursive.isChecked()

        assert all(
            not checkbox.isChecked()
            for checkbox
            in validate.validation_options.values()
        )

        assert (
            window.tabs.currentWidget().mode
            == "single"
        )

    finally:
        window.close()


def test_persistence_roundtrip(
    application,
    settings_path,
    tmp_path,
    monkeypatch,
):
    monkeypatch.chdir(tmp_path)

    first = app.MainWindow(
        settings=store(settings_path),
    )

    single = page(first, "single")
    batch = page(first, "batch")

    single.fields["reference"].setText(
        "references/single.docx"
    )

    batch.fields["reference"].setText(
        "references/batch.docx"
    )

    batch.fields["input_dir"].setText("documents")
    batch.fields["output_dir"].setText("converted")
    batch.fields["report_dir"].setText("reports")

    batch.recursive.setChecked(True)

    first.tabs.setCurrentWidget(batch)

    first.resize(740, 540)

    assert first.close()

    saved = store(settings_path)

    geometry = saved.value("window/geometry")

    assert isinstance(geometry, QByteArray)
    assert not geometry.isEmpty()

    second = app.MainWindow(settings=saved)

    try:
        single = page(second, "single")
        batch = page(second, "batch")

        assert (
            single.fields["reference"].text()
            == str(tmp_path / "references/single.docx")
        )

        assert (
            batch.fields["reference"].text()
            == str(tmp_path / "references/batch.docx")
        )

        assert (
            batch.fields["input_dir"].text()
            == str(tmp_path / "documents")
        )

        assert (
            batch.fields["output_dir"].text()
            == str(tmp_path / "converted")
        )

        assert (
            batch.fields["report_dir"].text()
            == str(tmp_path / "reports")
        )

        assert batch.recursive.isChecked()

        assert (
            second.tabs.currentWidget().mode
            == "batch"
        )

    finally:
        second.close()


def test_excluded_fields(
    application,
    settings_path,
):
    first = app.MainWindow(
        settings=store(settings_path),
    )

    single = page(first, "single")
    analyze = page(first, "analyze")
    validate = page(first, "validate")

    single.fields["source"].setText("private.docx")

    single.fields["output"].setText(
        "converted-private.docx"
    )

    analyze.fields["source"].setText("private.docx")

    validate.fields["source"].setText("private.docx")

    validate.fields["converted"].setText(
        "converted-private.docx"
    )

    for checkbox in validate.validation_options.values():
        checkbox.setChecked(True)

    assert first.close()

    saved = store(settings_path)

    assert not saved.contains(
        "workspace/single/source"
    )

    assert not saved.contains(
        "workspace/single/output"
    )

    assert not saved.contains(
        "workspace/validate/sap_cover"
    )

    assert not saved.contains(
        "workspace/validate/sap_toc"
    )

    assert not saved.contains(
        "workspace/validate/sap_overview"
    )
    for option in ("sap_records", "sap_story", "sap_presentation"):
        assert not saved.contains(f"workspace/validate/{option}")

    second = app.MainWindow(settings=saved)

    try:
        for mode, name in (
            ("single", "source"),
            ("single", "output"),
            ("analyze", "source"),
            ("validate", "source"),
            ("validate", "converted"),
        ):
            assert (
                page(second, mode).fields[name].text()
                == ""
            )

        assert all(
            not checkbox.isChecked()
            for checkbox in (
                page(second, "validate")
                .validation_options.values()
            )
        )

    finally:
        second.close()


def test_invalid_preferences(
    application,
    settings_path,
):
    settings = store(settings_path)

    settings.setValue(
        "window/active_mode",
        "unknown-mode",
    )

    settings.setValue(
        "window/geometry",
        "invalid geometry",
    )

    settings.setValue(
        "workspace/batch/recursive",
        "invalid boolean",
    )

    settings.setValue(
        "workspace/batch/input_dir",
        ["invalid", "path"],
    )

    settings.sync()

    window = app.MainWindow(settings=settings)

    try:
        batch = page(window, "batch")

        assert batch.fields["input_dir"].text() == "input"

        assert not batch.recursive.isChecked()

        assert (
            window.tabs.currentWidget().mode
            == "single"
        )

        assert read_bool(
            settings,
            "workspace/batch/recursive",
            default=True,
        ) is True

    finally:
        window.close()


def test_busy_window_does_not_save(
    application,
    settings_path,
):
    settings = store(settings_path)

    window = app.MainWindow(settings=settings)

    window.worker = object()

    try:
        assert not window.close()

        assert not settings.contains(
            "window/geometry"
        )

    finally:
        window.worker = None
        window.close()


def test_save_failure_does_not_block_close(
    application,
    settings_path,
    monkeypatch,
):
    window = app.MainWindow(
        settings=store(settings_path),
    )

    messages = []

    def fail(*args, **kwargs):
        raise OSError("Settings unavailable")

    monkeypatch.setattr(
        app,
        "save_preferences",
        fail,
    )

    monkeypatch.setattr(
        QMessageBox,
        "warning",
        lambda parent, title, text: (
            messages.append((title, text))
        ),
    )

    assert window.close()

    assert messages == [
        (
            "Unable to save preferences",
            "Settings unavailable",
        ),
    ]
