import os

import pytest

pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6.QtCore import QSettings, Qt
from PySide6.QtWidgets import (
    QApplication,
    QFormLayout,
    QHeaderView,
    QLabel,
    QScrollArea,
    QSplitter,
    QTableWidget,
)

from docx_table_converter.gui import app
from docx_table_converter.gui.layout import OPERATION_INTROS


@pytest.fixture(scope="session")
def application():
    instance = QApplication.instance()

    if instance is None:
        instance = QApplication([])

    return instance


@pytest.fixture
def window(application, tmp_path):
    settings = QSettings(
        str(tmp_path / "preferences.ini"),
        QSettings.Format.IniFormat,
    )

    settings.setFallbacksEnabled(False)

    instance = app.MainWindow(settings=settings)

    yield instance

    instance.close()


def test_workspace_structure(window):
    workspace = window.workspace

    assert isinstance(workspace, QSplitter)

    assert workspace.orientation() == Qt.Orientation.Vertical

    assert workspace.count() == 2

    assert not workspace.childrenCollapsible()

    operations = workspace.widget(0)
    results = workspace.widget(1)

    assert isinstance(operations, QScrollArea)

    assert operations.widgetResizable()

    assert operations.widget() is window.tabs

    assert results.isAncestorOf(window.status)
    assert results.isAncestorOf(window.progress)
    assert results.isAncestorOf(window.result_view)
    assert results.isAncestorOf(window.cancel_button)

    assert (
        results.findChild(
            QLabel,
            "resultsHeading",
        ).text()
        == "Results"
    )


def test_operation_form_layout(window):
    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        title = page.findChild(
            QLabel,
            "operationHeading",
        )

        assert title is not None

        assert title.text() == OPERATION_INTROS[page.mode][0]

        assert title.font().bold()

        assert page.form.rowWrapPolicy() == QFormLayout.RowWrapPolicy.WrapLongRows


def test_feedback_emphasis(window, tmp_path):
    page = next(
        window.tabs.widget(index)
        for index in range(window.tabs.count())
        if window.tabs.widget(index).mode == "analyze"
    )

    feedback = page.path_feedback
    label = feedback.labels["source"]

    assert label.text().startswith("Required:")
    assert not label.font().bold()

    assert not feedback.run_button.isEnabled()

    source = tmp_path / "source.docx"
    source.touch()

    page.fields["source"].setText(str(source))

    assert label.text().startswith("Valid:")
    assert not label.font().bold()

    page.fields["source"].setText("missing.docx")

    assert label.text().startswith("Error:")
    assert label.font().bold()


def test_report_toolbar_alignment(window):
    view = window.result_view

    toolbar = view.layout().itemAt(0).layout()

    assert toolbar.itemAt(0).widget() is view.open_button
    assert toolbar.itemAt(1).widget() is view.copy_button
    assert toolbar.itemAt(2).widget() is view.export_button

    assert toolbar.itemAt(3).spacerItem() is not None

    assert view.layout().itemAt(1).widget() is view.tabs


def test_result_table_presentation(window):
    window.result_view.set_result(
        {
            "top_level_tables": 0,
            "paragraphs": 12,
            "drawings": 3,
            "media_files": 3,
        }
    )

    table = window.result_view.tabs.widget(0)

    assert isinstance(table, QTableWidget)

    assert table.alternatingRowColors()

    assert (
        table.horizontalHeader().sectionResizeMode(0)
        == QHeaderView.ResizeMode.Interactive
    )

    assert table.horizontalHeader().minimumSectionSize() >= 80

    assert (
        table.verticalHeader().minimumSectionSize() >= table.fontMetrics().height() + 10
    )

    assert table.accessibleDescription()

    assert table.editTriggers() == QTableWidget.EditTrigger.NoEditTriggers


def test_operations_fit_when_space_is_available(window, application):
    window.resize(900, 680)
    window.show()

    area = window.workspace.widget(0)

    for width, height in [
        (900, 680),
        (800, 600),
        (1920, 1080),
    ]:
        window.resize(width, height)

        for index in range(window.tabs.count()):
            window.tabs.setCurrentIndex(index)

            application.processEvents()

            assert all(
                size > 0
                for size in window.workspace.sizes()
            )

            if width == 1920:
                assert area.verticalScrollBar().maximum() == 0


def test_reset_fits_forms_after_manual_resize(window, application):
    window.resize(1100, 900)
    window.show()

    application.processEvents()

    workspace = window.workspace

    workspace.setSizes([140, 650])

    application.processEvents()

    assert workspace.widget(0).verticalScrollBar().maximum() > 0

    window.appearance.reset_panels.trigger()

    application.processEvents()

    assert workspace.widget(0).verticalScrollBar().maximum() == 0


def test_feedback_aligned_with_fields(window):
    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        for name, edit in page.fields.items():
            row, _ = page.form.getWidgetPosition(
                edit.parentWidget()
            )

            hint = page.path_feedback.labels[name]

            assert page.form.getWidgetPosition(hint) == (
                row + 1,
                QFormLayout.ItemRole.FieldRole,
            )


def test_single_output_guidance(window):
    page = window.tabs.widget(0)

    output = page.fields["output"]
    hint = page.path_feedback.labels["output"].text()

    assert "folder" in hint
    assert "original filename" in hint

    assert output.accessibleDescription() == hint
