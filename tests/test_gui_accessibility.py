import os

import pytest


pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6.QtCore import QSettings, Qt
from PySide6.QtGui import QAccessible
from PySide6.QtTest import QTest
from PySide6.QtWidgets import (
    QApplication,
    QPushButton,
    QTableWidget,
)

from docx_table_converter.gui import app
from docx_table_converter.gui.accessibility import (
    ACTION_NAMES,
    OPERATION_NAMES,
)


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

    instance.resize(1100, 900)
    instance.show()
    instance.activateWindow()

    application.processEvents()

    yield instance

    instance.close()


def page_for(window, mode):
    return next(
        window.tabs.widget(index)
        for index in range(window.tabs.count())
        if window.tabs.widget(index).mode == mode
    )


def test_control_semantics(window):
    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        assert (
            page.accessibleName()
            == OPERATION_NAMES[page.mode]
        )

        for edit in page.fields.values():
            assert edit.accessibleName()
            assert edit.accessibleDescription()

            browse = edit.parentWidget().findChild(
                QPushButton
            )

            assert browse.accessibleName().startswith(
                "Browse "
            )

            assert browse.accessibleDescription()

        feedback = page.path_feedback

        assert (
            feedback.run_button.accessibleName()
            == ACTION_NAMES[page.mode]
        )

        assert feedback.run_button.accessibleDescription()
        assert feedback.recheck_button.accessibleDescription()

    batch = page_for(window, "batch")

    assert batch.recursive.accessibleName()
    assert batch.recursive.accessibleDescription()

    validate = page_for(window, "validate")

    for checkbox in validate.validation_options.values():
        assert checkbox.accessibleName()
        assert checkbox.accessibleDescription()

    assert window.progress.accessibleName()
    assert window.cancel_button.accessibleDescription()


@pytest.mark.parametrize(
    "mode",
    ["single", "batch"],
)
def test_form_tab_order(
    window,
    application,
    mode,
):
    page = page_for(window, mode)

    window.tabs.setCurrentWidget(page)

    application.processEvents()

    fields = list(page.fields.values())

    first = fields[0]
    second = fields[1]

    browse = first.parentWidget().findChild(
        QPushButton
    )

    first.setFocus()

    application.processEvents()

    assert first.hasFocus()

    QTest.keyClick(
        first,
        Qt.Key.Key_Tab,
    )

    assert browse.hasFocus()

    QTest.keyClick(
        browse,
        Qt.Key.Key_Tab,
    )

    assert second.hasFocus()

    QTest.keyClick(
        second,
        Qt.Key.Key_Tab,
        Qt.KeyboardModifier.ShiftModifier,
    )

    assert browse.hasFocus()


def test_operation_navigation(window):
    navigation = window.navigation

    for index, mode in enumerate(OPERATION_NAMES):
        action = navigation.operation_actions[mode]

        assert (
            action.shortcut().toString()
            == f"Ctrl+{index + 1}"
        )

        action.trigger()

        assert (
            window.tabs.currentWidget().mode
            == mode
        )

    assert window.tabs.tabBar().hasFocus()


def test_workspace_panel_navigation(
    window,
    application,
):
    navigation = window.navigation

    navigation.focus_operations_action.trigger()

    assert window.tabs.tabBar().hasFocus()

    navigation.switch_panel_action.trigger()

    application.processEvents()

    assert (
        window.result_view.tabs.tabBar().hasFocus()
    )

    navigation.switch_panel_action.trigger()

    assert window.tabs.tabBar().hasFocus()

    assert (
        navigation.switch_panel_action
        .shortcut().toString()
        == "F6"
    )


def test_busy_navigation_protection(
    window,
    application,
):
    navigation = window.navigation

    previous = window.tabs.currentIndex()

    window.tabs.setEnabled(False)
    window.result_view.setEnabled(False)

    navigation.set_busy(True)

    try:
        assert all(
            not action.isEnabled()
            for action in (
                navigation.operation_actions.values()
            )
        )

        assert not (
            navigation.focus_operations_action.isEnabled()
        )

        assert not (
            navigation.focus_results_action.isEnabled()
        )

        navigation.select_operation(
            (previous + 1) % window.tabs.count()
        )

        assert window.tabs.currentIndex() == previous

        window.cancel_button.show()
        window.cancel_button.setEnabled(True)

        navigation.switch_panel()

        application.processEvents()

        assert window.cancel_button.hasFocus()

    finally:
        window.cancel_button.hide()
        window.cancel_button.setEnabled(False)

        window.tabs.setEnabled(True)
        window.result_view.setEnabled(True)

        navigation.set_busy(False)

    assert all(
        action.isEnabled()
        for action in (
            navigation.operation_actions.values()
        )
    )


def test_results_keyboard_configuration(window):
    view = window.result_view

    view.set_result({
        "top_level_tables": 0,
        "paragraphs": 12,
        "drawings": 3,
        "media_files": 3,
    })

    assert view.raw.tabChangesFocus()
    assert view.raw.isReadOnly()

    assert view.open_button.accessibleDescription()
    assert view.copy_button.accessibleDescription()
    assert view.export_button.accessibleDescription()

    tables = [
        view.tabs.widget(index)
        for index in range(view.tabs.count())
        if isinstance(
            view.tabs.widget(index),
            QTableWidget,
        )
    ]

    assert tables

    for table in tables:
        assert not table.tabKeyNavigation()

        assert "Tab to leave" in (
            table.accessibleDescription()
        )

        assert table.accessibleName()


def test_native_accessible_interface(window):
    page = page_for(window, "single")

    window.tabs.setCurrentWidget(page)

    edit = page.fields["source"]

    interface = QAccessible.queryAccessibleInterface(
        edit
    )

    assert interface is not None
    assert interface.isValid()

    assert (
        interface.text(QAccessible.Text.Name)
        == edit.accessibleName()
    )

    assert (
        interface.text(QAccessible.Text.Description)
        == edit.accessibleDescription()
    )

    assert (
        interface.role()
        == QAccessible.Role.EditableText
    )


def test_overview_validation_keyboard_navigation(window, application):
    page = page_for(window, "validate")
    window.tabs.setCurrentWidget(page)
    application.processEvents()
    toc = page.validation_options["sap_toc"]
    overview = page.validation_options["sap_overview"]
    assert not overview.isChecked()
    assert "Overview" in overview.accessibleName()
    assert "floating-to-inline" in overview.accessibleDescription()
    toc.setFocus()
    application.processEvents()
    assert toc.hasFocus()
    QTest.keyClick(toc, Qt.Key.Key_Tab)
    assert overview.hasFocus()
    QTest.keyClick(overview, Qt.Key.Key_Space)
    assert overview.isChecked()
    QTest.keyClick(overview, Qt.Key.Key_Space)
    assert not overview.isChecked()


def test_overview_authorization_worker_forwarding(application, monkeypatch):
    calls = []
    completed = []
    failed = []

    def execute(mode, values, **options):
        calls.append((mode, values, options))
        return "Validation complete", {"status": "REVIEW"}

    monkeypatch.setattr(app, "execute", execute)
    worker = app.Worker(
        "validate", {"sap_overview": True}, dry_run=False, recursive=False,
    )
    worker.completed.connect(lambda message, result: completed.append((message, result)))
    worker.failed.connect(failed.append)
    worker.run()
    assert calls == [("validate", {"sap_overview": True}, {"dry_run": False, "recursive": False})]
    assert completed == [("Validation complete", {"status": "REVIEW"})]
    assert not failed
