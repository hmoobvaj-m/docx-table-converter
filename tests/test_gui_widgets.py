import os

import pytest


pytest.importorskip("PySide6")

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QEventLoop, QSettings, QTimer
from PySide6.QtWidgets import QApplication

from docx_table_converter.gui import app


@pytest.fixture(scope="session")
def application():
    instance = QApplication.instance()

    if instance is None:
        instance = QApplication([])

    return instance


@pytest.fixture
def window(application, tmp_path):
    settings = QSettings(
        str(tmp_path / "settings.ini"),
        QSettings.Format.IniFormat,
    )

    settings.setFallbacksEnabled(False)

    instance = app.MainWindow(settings=settings)

    yield instance

    instance.close()


def test_window_structure(window):
    assert window.tabs.count() == 4

    assert [
        window.tabs.tabText(index)
        for index in range(window.tabs.count())
    ] == [
        "Single document",
        "Batch conversion",
        "Analyze",
        "Validate",
    ]

    assert window.results.isReadOnly()
    assert window.results.accessibleName()

    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        assert all(
            edit.accessibleName()
            for edit in page.fields.values()
        )


def test_background_operation(window, monkeypatch):
    def execute(*args, **kwargs):
        return (
            "Published — validation: REVIEW",
            {
                "validation": {
                    "status": "REVIEW",
                },
            },
        )

    monkeypatch.setattr(app, "execute", execute)

    window.start_operation("single", {}, False, False)

    worker = window.worker

    assert worker is not None
    assert not window.tabs.isEnabled()

    loop = QEventLoop()
    timer = QTimer()

    timer.setSingleShot(True)
    timer.timeout.connect(loop.quit)

    worker.finished.connect(loop.quit)

    timer.start(5000)
    loop.exec()
    timer.stop()

    assert window.worker is None
    assert window.tabs.isEnabled()

    assert "REVIEW" in window.status.text()
    assert "REVIEW" in window.results.toPlainText()


def test_analyze_submission(window):
    page = window.tabs.widget(2)

    assert page.mode == "analyze"
    assert set(page.fields) == {"source"}

    page.fields["source"].setText("source.docx")

    requests = []

    page.requested.disconnect(window.start_operation)

    page.requested.connect(
        lambda *args: requests.append(args)
    )

    page.submit(False)

    assert requests == [
        (
            "analyze",
            {"source": "source.docx"},
            False,
            False,
        ),
    ]


def test_validate_submission(window):
    page = window.tabs.widget(3)

    assert page.mode == "validate"
    assert set(page.fields) == {"source", "converted"}

    assert set(page.validation_options) == {
        "sap_cover",
        "sap_toc",
        "sap_overview",
        "sap_records",
        "sap_story",
        "sap_presentation",
    }

    assert all(
        not checkbox.isChecked()
        for checkbox in page.validation_options.values()
    )

    page.fields["source"].setText("source.docx")
    page.fields["converted"].setText("converted.docx")

    for checkbox in page.validation_options.values():
        assert checkbox.accessibleName()
        checkbox.setChecked(True)

    requests = []

    page.requested.disconnect(window.start_operation)

    page.requested.connect(
        lambda *args: requests.append(args)
    )

    page.submit(False)

    assert requests == [
        (
            "validate",
            {
                "source": "source.docx",
                "converted": "converted.docx",
                "sap_cover": True,
                "sap_toc": True,
                "sap_overview": True,
                "sap_records": True,
                "sap_story": True,
                "sap_presentation": True,
            },
            False,
            False,
        ),
    ]


def test_single_browse_preserves_original_filename(window, monkeypatch, tmp_path):
    page = window.tabs.widget(0)
    source = tmp_path / "My Source.DOCX"
    output = tmp_path / "converted"
    source.touch()
    output.mkdir()
    page.fields["source"].setText(str(source))
    monkeypatch.setattr(app.QFileDialog, "getExistingDirectory", lambda *args: str(output))
    page.choose(page.fields["output"], "single-output")
    assert page.fields["output"].text() == str(output / source.name)
