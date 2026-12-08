"""Accessible operation announcements and focus management."""

from PySide6 import QtGui
from PySide6.QtCore import QObject, Qt, Slot
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QFocusFrame,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QTabBar,
    QWidget,
)

from .accessibility import OPERATION_NAMES


MILESTONES = (25, 50, 75)

FOCUS_WIDGETS = (
    QAbstractItemView,
    QCheckBox,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QTabBar,
)


def dispatch_event(event):
    QtGui.QAccessible.updateAccessibility(event)


def emit_announcement(widget, message):
    message = str(message).strip()

    if not message:
        return False

    event_type = getattr(
        QtGui,
        "QAccessibleAnnouncementEvent",
        None,
    )

    if event_type is None:
        return False

    event = event_type(widget, message)

    event.setPoliteness(
        QtGui.QAccessible.AnnouncementPoliteness.Polite
    )

    dispatch_event(event)

    return True


class FocusFrame(QFocusFrame):
    """Supplement native focus indications in explicit themes."""

    def paintEvent(self, event):
        application = QApplication.instance()

        mode = application.property("adaAppearance")

        if mode not in ("light", "dark"):
            super().paintEvent(event)
            return

        if self.widget() is None:
            return

        painter = QPainter(self)

        try:
            outer = (
                "#1d4ed8"
                if mode == "light"
                else "#93c5fd"
            )

            inner = (
                "#ffffff"
                if mode == "light"
                else "#111827"
            )

            painter.setPen(QColor(outer))

            painter.drawRect(
                self.rect().adjusted(0, 0, -1, -1)
            )

            painter.setPen(QColor(inner))

            painter.drawRect(
                self.rect().adjusted(1, 1, -2, -2)
            )

        finally:
            painter.end()


class FocusFrameController(QObject):
    def __init__(self, window):
        super().__init__(window)

        self.window = window

        self.frame = FocusFrame(window)

        self.frame.setFocusPolicy(
            Qt.FocusPolicy.NoFocus
        )

        self.frame.setAttribute(
            Qt.WidgetAttribute.WA_TransparentForMouseEvents,
            True,
        )

        self.frame.hide()

        application = QApplication.instance()

        application.focusChanged.connect(
            self.track_focus
        )

        self.track_focus(
            None,
            application.focusWidget(),
        )

    @Slot(QWidget, QWidget)
    def track_focus(self, previous, current):
        if (
            current is None
            or not isinstance(current, FOCUS_WIDGETS)
            or not self.window.isAncestorOf(current)
            or not current.isEnabled()
            or not current.isVisible()
        ):
            self.frame.setWidget(None)
            return

        self.frame.setWidget(current)


class StatusAccessibility(QObject):
    def __init__(self, window):
        super().__init__(window)

        self.window = window

        self.mode = None
        self.pending = None
        self.cancel_pending = False
        self.last_milestone = 0

        window.status.setAccessibleName(
            "Operation status"
        )

        window.status.setAccessibleDescription(
            "Reports the current operation, "
            "processing outcome, or error."
        )

        window.status.setFocusPolicy(
            Qt.FocusPolicy.StrongFocus
        )

        self.focus_frame = FocusFrameController(
            window
        )

    def announce(self, message):
        return emit_announcement(
            self.window.status,
            message,
        )

    def can_move_focus(self):
        application = QApplication.instance()

        return (
            self.window.isVisible()
            and self.window.isActiveWindow()
            and application.activePopupWidget() is None
            and application.activeModalWidget() is None
        )

    def move_focus(self, widget):
        if not self.can_move_focus():
            return

        if not widget.isEnabled():
            return

        if not widget.isVisible():
            return

        widget.setFocus(
            Qt.FocusReason.OtherFocusReason
        )

    def start(self, mode, dry_run=False):
        self.mode = mode
        self.pending = None
        self.cancel_pending = False
        self.last_milestone = 0

        operation = OPERATION_NAMES[mode]

        message = (
            f"{operation} dry run started."
            if dry_run
            else f"{operation} started."
        )

        cancel_button = self.window.cancel_button

        if (
            mode == "batch"
            and cancel_button.isEnabled()
            and cancel_button.isVisible()
        ):
            self.move_focus(cancel_button)

        else:
            self.move_focus(self.window.status)

        self.announce(message)

    def progress(self, processed, total):
        if self.mode != "batch":
            return

        if self.cancel_pending:
            return

        if (
            total < 4
            or processed <= 0
            or processed >= total
        ):
            return

        percentage = processed * 100 // total

        reached = max(
            (
                milestone
                for milestone in MILESTONES
                if milestone <= percentage
            ),
            default=0,
        )

        if reached <= self.last_milestone:
            return

        self.last_milestone = reached

        self.announce(
            f"Batch progress: {processed} of "
            f"{total} documents processed. "
            f"{percentage} percent."
        )

    def cancel_requested(self):
        if self.mode != "batch":
            return

        if self.cancel_pending:
            return

        self.cancel_pending = True

        self.move_focus(self.window.status)

        self.announce(
            "Cancellation requested. "
            "The active document will finish safely "
            "before batch processing stops."
        )

    def complete(self, message):
        self.pending = ("result", str(message))

    def error(self, message):
        detail = str(message).strip()

        first_line = (
            detail.splitlines()[0]
            if detail
            else "An unexpected error occurred."
        )

        self.pending = (
            "error",
            f"Operation failed. {first_line} "
            "Additional details are available in Raw JSON.",
        )

    def saved_report(self, message):
        self.announce(message)

    def finish(self):
        pending = self.pending

        self.mode = None
        self.pending = None
        self.cancel_pending = False
        self.last_milestone = 0

        if pending is None:
            return

        outcome, message = pending

        view = self.window.result_view

        if self.can_move_focus():
            if outcome == "error":
                view.tabs.setCurrentWidget(view.raw)

                self.move_focus(view.raw)

            else:
                self.move_focus(
                    view.tabs.tabBar()
                )

        self.announce(message)
