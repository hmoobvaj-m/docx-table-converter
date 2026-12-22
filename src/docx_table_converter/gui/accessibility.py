"""Accessible widget semantics and keyboard navigation."""

from PySide6.QtCore import QObject, Qt
from PySide6.QtGui import QKeySequence
from PySide6.QtWidgets import (
    QApplication,
    QPushButton,
    QWidget,
)


OPERATION_NAMES = {
    "single": "Single-document conversion",
    "batch": "Batch conversion",
    "analyze": "Document analysis",
    "validate": "Document validation",
}


ACTION_NAMES = {
    "single": "Convert document",
    "batch": "Start batch conversion",
    "analyze": "Analyze document",
    "validate": "Validate documents",
}


def set_tab_order(widgets):
    for first, second in zip(widgets, widgets[1:]):
        QWidget.setTabOrder(first, second)


def configure_operation_accessibility(page):
    operation = OPERATION_NAMES[page.mode]

    page.setAccessibleName(operation)

    controls = []

    for name, edit in page.fields.items():
        edit.setFocusPolicy(
            Qt.FocusPolicy.StrongFocus
        )

        controls.append(edit)

        browse = edit.parentWidget().findChild(
            QPushButton
        )

        if browse is None:
            raise RuntimeError(
                f"Missing browse button for {name}."
            )

        browse.setAccessibleName(
            f"Browse {edit.accessibleName().lower()}"
        )

        browse.setAccessibleDescription(
            "Choose an output folder and keep the original filename."
            if page.mode == "single" and name == "output"
            else "Open a filesystem selection dialog."
        )

        controls.append(browse)

    if page.mode == "batch":
        page.recursive.setAccessibleName(
            "Include subdirectories"
        )

        page.recursive.setAccessibleDescription(
            "Include eligible DOCX documents "
            "within nested input directories."
        )

        controls.append(page.recursive)

    elif page.mode == "validate":
        descriptions = {
            "sap_cover": (
                "Allow recognized SAP cover normalization "
                "when comparing documents."
            ),
            "sap_toc": (
                "Verify the configured SAP heading "
                "hierarchy and table of contents."
            ),
            "sap_overview": (
                "Allow verified floating-to-inline picture changes "
                "in SAP Process Overview sections when comparing documents."
            ),
        }

        descriptions.update({
            "sap_records": "Allow source-verified record labels and numbered lists for nested SAP data tables.",
            "sap_story": "Verify the seven Global Bike Story narrative headings without requiring a TOC.",
            "sap_presentation": "Allow verified SAP cover logo relocation, decimal numbering and TOC typography, and native TOC heading pagination. Enable cover and TOC options as applicable.",
        })

        for name, checkbox in page.validation_options.items():
            checkbox.setAccessibleName(
                checkbox.text().replace("&", "")
            )

            checkbox.setAccessibleDescription(
                descriptions[name]
            )

            controls.append(checkbox)

    feedback = page.path_feedback

    feedback.recheck_button.setAccessibleDescription(
        "Refresh filesystem validation for all paths "
        "in the current operation."
    )

    controls.append(feedback.recheck_button)

    if feedback.dry_button is not None:
        feedback.dry_button.setAccessibleName(
            f"{operation} dry run"
        )

        feedback.dry_button.setAccessibleDescription(
            "Inspect conversion eligibility without "
            "writing documents or reports."
        )

        controls.append(feedback.dry_button)

    feedback.run_button.setAccessibleName(
        ACTION_NAMES[page.mode]
    )

    feedback.run_button.setAccessibleDescription(
        "Start the selected document operation. "
        "Required paths must be valid."
    )

    controls.append(feedback.run_button)

    set_tab_order(controls)

    return controls


def configure_results_accessibility(view):
    view.setAccessibleName(
        "Document operation results"
    )

    view.tabs.setAccessibleName(
        "Result views"
    )

    tab_bar = view.tabs.tabBar()

    tab_bar.setAccessibleName(
        "Result view tabs"
    )

    tab_bar.setAccessibleDescription(
        "Use the left and right arrow keys "
        "to select a result view."
    )

    tab_bar.setFocusPolicy(
        Qt.FocusPolicy.StrongFocus
    )

    descriptions = (
        (
            view.open_button,
            "Open saved report",
            "Load an existing JSON report "
            "without revalidating the document.",
        ),
        (
            view.copy_button,
            "Copy results JSON",
            "Copy the complete result data "
            "to the clipboard.",
        ),
        (
            view.export_button,
            "Export results report",
            "Save the current results as a new JSON file.",
        ),
    )

    for button, name, description in descriptions:
        button.setAccessibleName(name)

        button.setAccessibleDescription(description)

    view.raw.setAccessibleName(
        "Raw JSON results"
    )

    view.raw.setAccessibleDescription(
        "Read-only operation report. "
        "Use arrow keys to navigate the text. "
        "Press Tab to leave the report."
    )

    view.raw.setTabChangesFocus(True)

    set_tab_order([
        view.open_button,
        view.copy_button,
        view.export_button,
        tab_bar,
    ])


def configure_table_accessibility(table):
    table.setTabKeyNavigation(False)

    table.setAccessibleDescription(
        "Read-only results table. "
        "Use arrow keys to navigate cells "
        "and Tab to leave the table."
    )


class NavigationController(QObject):
    def __init__(self, window):
        super().__init__(window)

        self.window = window

        window.tabs.setAccessibleName(
            "Document operations"
        )

        tab_bar = window.tabs.tabBar()

        tab_bar.setAccessibleName(
            "Document operation tabs"
        )

        tab_bar.setAccessibleDescription(
            "Use arrow keys to select an operation."
        )

        tab_bar.setFocusPolicy(
            Qt.FocusPolicy.StrongFocus
        )

        self.operation_controls = {}

        for index in range(window.tabs.count()):
            page = window.tabs.widget(index)

            self.operation_controls[page.mode] = (
                configure_operation_accessibility(page)
            )

        configure_results_accessibility(
            window.result_view
        )

        window.progress.setAccessibleName(
            "Document processing progress"
        )

        window.progress.setAccessibleDescription(
            "Shows the progress of the current operation."
        )

        window.cancel_button.setAccessibleDescription(
            "Request cancellation after the active "
            "document finishes safely."
        )

        self.menu = window.menuBar().addMenu(
            "&Navigate"
        )

        self.operation_actions = {}

        for index in range(window.tabs.count()):
            page = window.tabs.widget(index)
            mode = page.mode

            action = self.menu.addAction(
                OPERATION_NAMES[mode]
            )

            action.setShortcut(
                QKeySequence(f"Ctrl+{index + 1}")
            )

            action.triggered.connect(
                lambda checked=False, index=index:
                    self.select_operation(index)
            )

            self.operation_actions[mode] = action

        self.menu.addSeparator()

        self.focus_operations_action = (
            self.menu.addAction("Focus Operations")
        )

        self.focus_operations_action.triggered.connect(
            self.focus_operations
        )

        self.focus_results_action = (
            self.menu.addAction("Focus Results")
        )

        self.focus_results_action.triggered.connect(
            self.focus_results
        )

        self.switch_panel_action = (
            self.menu.addAction("Switch Workspace Panel")
        )

        self.switch_panel_action.setShortcut(
            QKeySequence("F6")
        )

        self.switch_panel_action.triggered.connect(
            self.switch_panel
        )

    def set_busy(self, busy):
        for action in self.operation_actions.values():
            action.setEnabled(not busy)

        self.focus_operations_action.setEnabled(
            not busy
        )

        self.focus_results_action.setEnabled(
            not busy
        )

    def select_operation(self, index):
        if not self.window.tabs.isEnabled():
            return

        if not 0 <= index < self.window.tabs.count():
            return

        self.window.tabs.setCurrentIndex(index)

        self.focus_operations()

    def focus_operations(self):
        if self.window.tabs.isEnabled():
            self.window.tabs.tabBar().setFocus(
                Qt.FocusReason.ShortcutFocusReason
            )

    def focus_results(self):
        if self.window.result_view.isEnabled():
            self.window.result_view.tabs.tabBar().setFocus(
                Qt.FocusReason.ShortcutFocusReason
            )

    def switch_panel(self):
        window = self.window

        if not window.tabs.isEnabled():
            if (
                window.cancel_button.isEnabled()
                and window.cancel_button.isVisible()
            ):
                window.cancel_button.setFocus(
                    Qt.FocusReason.ShortcutFocusReason
                )

            else:
                window.status.setFocus(
                    Qt.FocusReason.ShortcutFocusReason
                )

            return

        focused = QApplication.focusWidget()

        view = window.result_view

        if (
            focused is view
            or (
                focused is not None
                and view.isAncestorOf(focused)
            )
        ):
            self.focus_operations()

        else:
            self.focus_results()
