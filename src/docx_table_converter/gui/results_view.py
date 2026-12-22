"""Native Qt presentation of document operation results."""

import json
from copy import deepcopy
from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFontDatabase
from PySide6.QtWidgets import (
    QApplication,
    QHeaderView,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from .accessibility import configure_table_accessibility
from .file_dialogs import (
    choose_open_file,
    choose_save_file,
    initial_directory,
)
from .layout import polish_result_table
from .results import build_sections, load_report, save_report


class ResultsView(QWidget):
    report_loaded = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)

        self.data = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        self.tabs = QTabWidget()
        self.tabs.setAccessibleName("Document result views")

        self.raw = QPlainTextEdit()
        self.raw.setReadOnly(True)

        self.raw.setFont(QFontDatabase.systemFont(QFontDatabase.SystemFont.FixedFont))
        self.raw.setAccessibleName("Complete JSON results")

        self.hint = QLabel()
        self.hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.hint.setWordWrap(True)
        self.hint.setTextFormat(Qt.TextFormat.PlainText)
        self.hint.setMargin(8)

        actions = QHBoxLayout()

        self.open_button = QPushButton("Open Report")
        self.copy_button = QPushButton("Copy JSON")
        self.export_button = QPushButton("Export Report")

        self.open_button.clicked.connect(self.open_report)
        self.copy_button.clicked.connect(self.copy_json)
        self.export_button.clicked.connect(self.export_report)

        actions.addWidget(self.open_button)
        actions.addWidget(self.copy_button)
        actions.addWidget(self.export_button)
        actions.addStretch()

        layout.addLayout(actions)
        layout.addWidget(self.tabs, 1)

        self.clear()

    def _reset(self):
        self.data = None

        while self.tabs.count():
            page = self.tabs.widget(0)
            self.tabs.removeTab(0)

            if page is not self.raw and page is not self.hint:
                page.deleteLater()

        self.raw.clear()

        self.copy_button.setEnabled(False)
        self.export_button.setEnabled(False)

    def clear(self, *, busy=False):
        self._reset()

        self.hint.setText(
            "Results will appear when processing finishes."
            if busy
            else "Run an operation or open a saved report to see results."
        )

        self.tabs.addTab(self.hint, "Summary")

    def show_error(self, message):
        self._reset()

        self.raw.setAccessibleName("Operation error")

        self.raw.setAccessibleDescription(
            "Read-only error details. Press Tab to leave."
        )

        self.raw.setPlainText(message)

        self.tabs.addTab(self.raw, "Error details")

    def make_table(self, name, headers, rows):
        table = QTableWidget(len(rows), len(headers))

        table.setAccessibleName(name)
        table.setHorizontalHeaderLabels(headers)

        table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)

        table.setAlternatingRowColors(True)

        polish_result_table(table)

        configure_table_accessibility(table)
        table.setWordWrap(True)

        table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)

        table.verticalHeader().hide()

        table.horizontalHeader().setStretchLastSection(True)

        table.verticalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.ResizeToContents
        )

        for row_index, row in enumerate(rows):
            for column_index, value in enumerate(row):
                table.setItem(
                    row_index,
                    column_index,
                    QTableWidgetItem(value),
                )

        for column in range(len(headers) - 1):
            table.resizeColumnToContents(column)

            table.setColumnWidth(
                column,
                min(table.columnWidth(column), 280),
            )

        table.resizeRowsToContents()

        return table

    def set_result(self, result):
        sections = build_sections(result)

        raw = json.dumps(
            result,
            indent=2,
            ensure_ascii=False,
            default=str,
        )

        self._reset()
        self.data = deepcopy(result)

        for index, (name, section) in enumerate(sections.items()):
            headers, rows = section

            table = self.make_table(name, headers, rows)

            self.tabs.insertTab(index, table, name)

        self.raw.setAccessibleName("Raw JSON results")

        self.raw.setAccessibleDescription(
            "Read-only operation report. "
            "Use arrow keys to navigate the text. "
            "Press Tab to leave the report."
        )

        self.raw.setPlainText(raw)
        self.tabs.addTab(self.raw, "Raw JSON")
        self.tabs.setCurrentIndex(0)

        self.copy_button.setEnabled(True)
        self.export_button.setEnabled(True)

    def open_report(self):
        filename, _ = choose_open_file(
            self,
            "Open saved report",
            initial_directory("reports"),
            "JSON reports (*.json)",
        )

        if not filename:
            return

        try:
            data = load_report(filename)
            self.set_result(data)

        except Exception as exc:
            QMessageBox.warning(
                self,
                "Unable to open report",
                str(exc),
            )
            return

        self.report_loaded.emit(f"Saved report: {filename} — not revalidated.")

    def copy_json(self):
        if self.data is not None:
            QApplication.clipboard().setText(self.raw.toPlainText())

    def export_report(self):
        if self.data is None:
            return

        filename, _ = choose_save_file(
            self,
            "Export operation report",
            str(Path(initial_directory("reports")) / "report.json"),
            "JSON reports (*.json)",
        )

        if not filename:
            return

        if not filename.lower().endswith(".json"):
            filename += ".json"

        try:
            save_report(filename, self.data)

        except Exception as exc:
            QMessageBox.warning(
                self,
                "Unable to export report",
                str(exc),
            )
