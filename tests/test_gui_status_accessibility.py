import os

import pytest


pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6 import QtGui
from PySide6.QtCore import QSettings, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from docx_table_converter.gui import (
    app,
    status_accessibility,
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

    instance = app.MainWindow(
        settings=settings,
    )

    instance.resize(1100, 900)
    instance.show()
    instance.activateWindow()

    application.processEvents()

    yield instance

    instance.close()

    application.processEvents()


@pytest.fixture
def announcements(monkeypatch):
    messages = []

    def capture(widget, message):
        messages.append(message)
        return True

    monkeypatch.setattr(
        status_accessibility,
        "emit_announcement",
        capture,
    )

    return messages


def wait_for_worker(window):
    for _ in range(500):
        if window.worker is None:
            return

        QTest.qWait(10)

    pytest.fail(
        "Background operation did not finish."
    )


def test_native_announcement_event(
    window,
    monkeypatch,
):
    if not hasattr(
        QtGui,
        "QAccessibleAnnouncementEvent",
    ):
        pytest.skip(
            "Native announcements require Qt 6.8 or newer."
        )

    captured = []

    def dispatch(event):
        captured.append(
            (
                event.message(),
                event.politeness(),
            )
        )

    monkeypatch.setattr(
        status_accessibility,
        "dispatch_event",
        dispatch,
    )

    assert status_accessibility.emit_announcement(
        window.status,
        "Document analysis completed.",
    )

    assert captured == [
        (
            "Document analysis completed.",
            QtGui.QAccessible.AnnouncementPoliteness.Polite,
        )
    ]

    assert not status_accessibility.emit_announcement(
        window.status,
        "   ",
    )

    assert len(captured) == 1


def test_batch_progress_milestones(
    window,
    announcements,
):
    controller = window.status_accessibility

    controller.start("batch")

    for processed in range(21):
        controller.progress(processed, 20)

    assert announcements == [
        "Batch conversion started.",
        (
            "Batch progress: 5 of 20 documents "
            "processed. 25 percent."
        ),
        (
            "Batch progress: 10 of 20 documents "
            "processed. 50 percent."
        ),
        (
            "Batch progress: 15 of 20 documents "
            "processed. 75 percent."
        ),
    ]

    # Repeated progress updates cannot replay milestones.
    controller.progress(15, 20)

    assert len(announcements) == 4

    # A new operation resets announcement state.
    controller.start("batch")

    controller.progress(5, 20)

    assert announcements[-1].endswith(
        "25 percent."
    )


def test_cancellation_announcements(
    window,
    announcements,
):
    controller = window.status_accessibility

    controller.start("batch")

    controller.progress(5, 20)

    controller.cancel_requested()
    controller.cancel_requested()

    controller.progress(10, 20)
    controller.progress(15, 20)

    assert sum(
        message.startswith("Cancellation requested.")
        for message in announcements
    ) == 1

    assert not any(
        "50 percent" in message
        or "75 percent" in message
        for message in announcements
    )

    controller.complete(
        "Batch cancelled. 5 of 20 documents processed."
    )

    controller.finish()

    assert announcements[-1] == (
        "Batch cancelled. 5 of 20 documents processed."
    )

    assert controller.mode is None
    assert not controller.cancel_pending


def test_saved_report_announcement(
    window,
    announcements,
):
    message = (
        "Saved report: validation.json "
        "— not revalidated."
    )

    window.result_view.report_loaded.emit(
        message
    )

    assert window.status.text() == message

    assert announcements == [message]


@pytest.mark.parametrize(
    "failure",
    [False, True],
)
def test_worker_announcement_and_focus(
    window,
    application,
    monkeypatch,
    announcements,
    failure,
):
    def execute(*args, **kwargs):
        if failure:
            raise RuntimeError(
                "Synthetic processing error."
            )

        return (
            "Document analysis completed.",
            {
                "top_level_tables": 0,
                "paragraphs": 12,
                "drawings": 3,
                "media_files": 3,
            },
        )

    monkeypatch.setattr(
        app,
        "execute",
        execute,
    )

    assert window.isActiveWindow()

    window.start_operation(
        "analyze",
        {},
        False,
        False,
    )

    assert announcements[0] == (
        "Document analysis started."
    )

    wait_for_worker(window)

    application.processEvents()

    assert window.tabs.isEnabled()
    assert window.result_view.isEnabled()

    if failure:
        assert "Operation failed." in (
            announcements[-1]
        )

        assert "Synthetic processing error." in (
            announcements[-1]
        )

        assert window.result_view.raw.hasFocus()

        assert (
            window.result_view.tabs.currentWidget()
            is window.result_view.raw
        )

    else:
        assert announcements[-1] == (
            "Document analysis completed."
        )

        assert (
            window.result_view.tabs.tabBar()
            .hasFocus()
        )


def test_inactive_window_focus_protection(
    window,
    monkeypatch,
    announcements,
):
    controller = window.status_accessibility

    window.tabs.tabBar().setFocus()

    monkeypatch.setattr(
        controller,
        "can_move_focus",
        lambda: False,
    )

    controller.complete(
        "Document analysis completed."
    )

    controller.finish()

    assert window.tabs.tabBar().hasFocus()

    assert announcements[-1] == (
        "Document analysis completed."
    )


def test_focus_frame_tracking(
    window,
    application,
):
    page = window.tabs.currentWidget()

    edit = next(
        iter(page.fields.values())
    )

    edit.setFocus()

    application.processEvents()

    frame = (
        window.status_accessibility.focus_frame.frame
    )

    assert frame.widget() is edit

    assert frame.focusPolicy() == (
        Qt.FocusPolicy.NoFocus
    )

    assert frame.testAttribute(
        Qt.WidgetAttribute.WA_TransparentForMouseEvents
    )

    window.status.setFocus()

    application.processEvents()

    assert frame.widget() is window.status


def test_busy_non_batch_status_navigation(
    window,
    application,
):
    window.tabs.setEnabled(False)
    window.result_view.setEnabled(False)

    window.navigation.set_busy(True)

    window.cancel_button.hide()
    window.cancel_button.setEnabled(False)

    try:
        window.navigation.switch_panel()

        application.processEvents()

        assert window.status.hasFocus()

        assert window.status.accessibleName() == (
            "Operation status"
        )

    finally:
        window.tabs.setEnabled(True)
        window.result_view.setEnabled(True)

        window.navigation.set_busy(False)
