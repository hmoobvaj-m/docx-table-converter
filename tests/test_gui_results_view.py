import json
import os

import pytest


pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6.QtWidgets import (
    QApplication,
    QTableWidget,
)

from docx_table_converter.gui import results_view
from docx_table_converter.gui.results_view import ResultsView


@pytest.fixture(scope="session")
def application():
    instance = QApplication.instance()

    if instance is None:
        instance = QApplication([])

    return instance


@pytest.fixture
def view(application):
    instance = ResultsView()

    yield instance

    instance.close()


@pytest.fixture
def report():
    return {
        "source": "source.docx",
        "converted": "converted.docx",
        "status": "REVIEW",
        "integrity_passed": True,
        "counts": {
            "PASS": 23,
            "FAIL": 0,
            "REVIEW": 3,
        },
        "checks": [
            {
                "name": "Drawings",
                "status": "PASS",
                "detail": 224,
            },
        ],
        "alt_text": {
            "described": 187,
            "declared_decorative": 0,
            "missing_description_candidates": [
                {
                    "type": "DrawingML",
                    "id": "293",
                    "name": "Rectangle 124",
                },
            ],
        },
    }


def test_structured_results(view, report):
    view.set_result(report)

    assert [
        view.tabs.tabText(index)
        for index in range(view.tabs.count())
    ] == [
        "Summary",
        "Integrity checks",
        "Alt-text candidates",
        "Raw JSON",
    ]

    assert view.tabs.currentIndex() == 0

    assert view.raw.isReadOnly()

    assert json.loads(view.raw.toPlainText()) == report

    checks = view.tabs.widget(1)

    assert isinstance(checks, QTableWidget)
    assert checks.rowCount() == 1
    assert checks.item(0, 1).text() == "PASS"
    assert checks.accessibleName()

    assert (
        checks.editTriggers()
        == QTableWidget.EditTrigger.NoEditTriggers
    )


def test_clear_results(view, report):
    view.set_result(report)
    view.clear()

    assert view.data is None
    assert view.tabs.count() == 1
    assert view.tabs.tabText(0) == "Summary"
    assert view.tabs.currentWidget() is view.hint
    assert not view.raw.toPlainText()
    assert not view.copy_button.isEnabled()
    assert not view.export_button.isEnabled()


def test_open_report(
    view,
    report,
    tmp_path,
    monkeypatch,
):
    path = tmp_path / "saved.json"

    path.write_text(json.dumps(report))

    monkeypatch.setattr(
        results_view,
        "choose_open_file",
        lambda *args, **kwargs: (
            str(path),
            "JSON reports (*.json)",
        ),
    )

    messages = []

    view.report_loaded.connect(messages.append)
    view.open_report()

    assert view.data == report
    assert "not revalidated" in messages[0]
    assert json.loads(view.raw.toPlainText()) == report


def test_copy_and_export(
    view,
    report,
    tmp_path,
    monkeypatch,
):
    view.set_result(report)
    view.copy_json()

    assert json.loads(
        QApplication.clipboard().text()
    ) == report

    destination = tmp_path / "exported.json"

    monkeypatch.setattr(
        results_view,
        "choose_save_file",
        lambda *args, **kwargs: (
            str(destination),
            "JSON reports (*.json)",
        ),
    )

    view.export_report()

    assert json.loads(destination.read_text()) == report


def test_report_toolbar_position(view):
    layout = view.layout()

    assert layout.count() == 2

    toolbar = layout.itemAt(0).layout()

    assert toolbar is not None

    assert toolbar.indexOf(view.open_button) >= 0
    assert toolbar.indexOf(view.copy_button) >= 0
    assert toolbar.indexOf(view.export_button) >= 0

    assert layout.itemAt(1).widget() is view.tabs

    assert view.open_button.isEnabled()
    assert not view.copy_button.isEnabled()
    assert not view.export_button.isEnabled()


def test_empty_and_processing_states(view):
    assert view.tabs.currentWidget() is view.hint
    assert "saved report" in view.hint.text()

    assert view.open_button.isEnabled()
    assert not view.copy_button.isEnabled()
    assert not view.export_button.isEnabled()

    view.clear(busy=True)

    assert "processing" in view.hint.text()
    assert view.tabs.indexOf(view.raw) == -1


def test_error_then_recovery(view, report):
    view.set_result(report)

    view.show_error("Could not read document")

    assert view.tabs.count() == 1
    assert view.tabs.currentWidget() is view.raw
    assert view.tabs.tabText(0) == "Error details"

    assert view.raw.toPlainText() == "Could not read document"

    assert view.data is None

    assert not view.copy_button.isEnabled()
    assert not view.export_button.isEnabled()

    view.set_result(report)

    assert view.tabs.currentIndex() == 0
    assert view.raw.accessibleName() == "Raw JSON results"

    assert json.loads(view.raw.toPlainText()) == report
