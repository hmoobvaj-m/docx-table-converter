"""Qt desktop interface for the verified conversion backend."""

import json
from pathlib import Path

from PySide6.QtCore import QThread, Signal, Slot
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .tasks import execute


REFERENCE = Path(
    "references/DRAFT SD Case Study (BP) WCAG Test (004).docx"
)


class Worker(QThread):
    completed = Signal(str, object)
    failed = Signal(str)

    def __init__(
        self,
        mode,
        values,
        *,
        dry_run,
        recursive,
        parent=None,
    ):
        super().__init__(parent)

        self.mode = mode
        self.values = dict(values)
        self.dry_run = dry_run
        self.recursive = recursive

    def run(self):
        try:
            message, result = execute(
                self.mode,
                self.values,
                dry_run=self.dry_run,
                recursive=self.recursive,
            )

        except Exception as exc:
            self.failed.emit(
                f"{type(exc).__name__}: {exc}"
            )

        else:
            self.completed.emit(message, result)


class ConversionPage(QWidget):
    requested = Signal(str, object, bool, bool)

    def __init__(self, mode):
        super().__init__()

        self.mode = mode
        self.fields = {}

        layout = QVBoxLayout(self)

        self.form = QFormLayout()

        layout.addLayout(self.form)

        if mode == "single":
            self.add_path(
                "source",
                "&Source document",
                "open",
            )

            self.add_path(
                "reference",
                "&Reference document",
                "open",
                str(REFERENCE),
            )

            self.add_path(
                "output",
                "&Output document",
                "save",
            )

        else:
            self.add_path(
                "input_dir",
                "&Input directory",
                "directory",
                "input",
            )

            self.add_path(
                "reference",
                "&Reference document",
                "open",
                str(REFERENCE),
            )

            self.add_path(
                "output_dir",
                "&Output directory",
                "directory",
                "output",
            )

            self.add_path(
                "report_dir",
                "Re&port directory",
                "directory",
                "reports",
            )

        self.form.addRow(
            "Profile",
            QLabel("SAP Case Study"),
        )

        self.recursive = QCheckBox(
            "Include subdirectories"
        )

        if mode == "batch":
            self.form.addRow(self.recursive)

        actions = QHBoxLayout()

        actions.addStretch()

        dry = QPushButton("&Dry Run")

        run = QPushButton(
            "&Convert Document"
            if mode == "single"
            else "&Start Batch"
        )

        dry.clicked.connect(
            lambda: self.submit(True)
        )

        run.clicked.connect(
            lambda: self.submit(False)
        )

        actions.addWidget(dry)
        actions.addWidget(run)

        layout.addLayout(actions)
        layout.addStretch()

    def add_path(
        self,
        key,
        label,
        kind,
        default="",
    ):
        edit = QLineEdit(default)

        edit.setAccessibleName(
            label.replace("&", "")
        )

        browse = QPushButton("Browse…")

        browse.setAccessibleName(
            f"Browse {label.replace('&', '').lower()}"
        )

        browse.clicked.connect(
            lambda: self.choose(edit, kind)
        )

        row = QWidget()

        layout = QHBoxLayout(row)

        layout.setContentsMargins(
            0, 0, 0, 0
        )

        layout.addWidget(edit, 1)
        layout.addWidget(browse)

        caption = QLabel(label)

        caption.setBuddy(edit)

        self.form.addRow(caption, row)

        self.fields[key] = edit

    def choose(self, edit, kind):
        start = str(
            Path(edit.text() or ".")
            .expanduser()
            .absolute()
        )

        if kind == "directory":
            selected = QFileDialog.getExistingDirectory(
                self,
                "Select directory",
                start,
            )

        elif kind == "save":
            selected, _ = QFileDialog.getSaveFileName(
                self,
                "Output document",
                start,
                "Word documents (*.docx)",
            )

            if (
                selected
                and not selected.lower().endswith(".docx")
            ):
                selected += ".docx"

        else:
            selected, _ = QFileDialog.getOpenFileName(
                self,
                "Select document",
                start,
                "Word documents (*.docx)",
            )

        if selected:
            edit.setText(selected)

    def submit(self, dry_run):
        self.requested.emit(
            self.mode,
            {
                key: edit.text()
                for key, edit in self.fields.items()
            },
            dry_run,
            self.recursive.isChecked(),
        )


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()

        self.setWindowTitle(
            "ADA Document Converter"
        )

        self.resize(900, 680)

        self.worker = None

        central = QWidget()

        layout = QVBoxLayout(central)

        self.tabs = QTabWidget()

        self.tabs.setAccessibleName(
            "Conversion mode"
        )

        for mode, title in (
            ("single", "Single document"),
            ("batch", "Batch conversion"),
        ):
            page = ConversionPage(mode)

            page.requested.connect(
                self.start_operation
            )

            self.tabs.addTab(page, title)

        layout.addWidget(self.tabs)

        self.status = QLabel("Ready")

        self.status.setWordWrap(True)

        self.status.setAccessibleName(
            "Operation status"
        )

        layout.addWidget(self.status)

        self.progress = QProgressBar()

        self.progress.setRange(0, 0)

        self.progress.setAccessibleName(
            "Processing in progress"
        )

        self.progress.hide()

        layout.addWidget(self.progress)

        label = QLabel("&Results")

        self.results = QPlainTextEdit()

        self.results.setReadOnly(True)

        self.results.setAccessibleName(
            "Conversion and validation results"
        )

        label.setBuddy(self.results)

        layout.addWidget(label)
        layout.addWidget(self.results, 1)

        self.setCentralWidget(central)

    @Slot(str, object, bool, bool)
    def start_operation(
        self,
        mode,
        values,
        dry_run,
        recursive,
    ):
        if self.worker is not None:
            return

        self.tabs.setEnabled(False)

        self.results.clear()

        self.status.setText("Processing…")

        self.progress.show()

        self.worker = Worker(
            mode,
            values,
            dry_run=dry_run,
            recursive=recursive,
            parent=self,
        )

        self.worker.completed.connect(
            self.show_result
        )

        self.worker.failed.connect(
            self.show_error
        )

        self.worker.finished.connect(
            self.operation_finished
        )

        self.worker.finished.connect(
            self.worker.deleteLater
        )

        self.worker.start()

    @Slot(str, object)
    def show_result(self, message, result):
        self.status.setText(message)

        self.results.setPlainText(
            json.dumps(
                result,
                indent=2,
                ensure_ascii=False,
                default=str,
            )
        )

    @Slot(str)
    def show_error(self, message):
        self.status.setText("Operation failed")

        self.results.setPlainText(message)

    @Slot()
    def operation_finished(self):
        self.worker = None

        self.progress.hide()

        self.tabs.setEnabled(True)

    def closeEvent(self, event):
        if self.worker is not None:
            self.status.setText(
                "Processing is active; "
                "close after it completes."
            )

            event.ignore()

        else:
            super().closeEvent(event)


def launch():
    app = QApplication(
        ["ADA Document Converter"]
    )

    window = MainWindow()

    window.show()

    return app.exec()
