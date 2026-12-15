"""Qt desktop interface for the verified conversion backend."""

from pathlib import Path
from threading import Event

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
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .accessibility import NavigationController
from .status_accessibility import StatusAccessibility
from .appearance import AppearanceController
from .layout import (
    configure_operation_form,
    configure_status,
    create_workspace,
)
from .path_feedback import PathFeedback
from .results_view import ResultsView
from .settings import (
    create_settings,
    restore_preferences,
    save_preferences,
)
from .tasks import execute

REFERENCE = Path("references/DRAFT SD Case Study (BP) WCAG Test (004).docx")

TABS = {
    "single": "Single document",
    "batch": "Batch conversion",
    "analyze": "Analyze",
    "validate": "Validate",
}

ACTION_LABELS = {
    "single": "&Convert Document",
    "batch": "&Start Batch",
    "analyze": "&Analyze Document",
    "validate": "&Validate Documents",
}


class Worker(QThread):
    completed = Signal(str, object)
    failed = Signal(str)
    progress_changed = Signal(object)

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
        self.cancel_event = Event()

    def request_cancel(self):
        self.cancel_event.set()

    def run(self):
        try:
            options = {
                "dry_run": self.dry_run,
                "recursive": self.recursive,
            }

            if self.mode == "batch":
                options.update(
                    {
                        "on_progress": self.progress_changed.emit,
                        "cancel_requested": self.cancel_event.is_set,
                    }
                )

            message, result = execute(
                self.mode,
                self.values,
                **options,
            )

        except Exception as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")

        else:
            self.completed.emit(message, result)


class ConversionPage(QWidget):
    requested = Signal(str, object, bool, bool)

    def __init__(self, mode):
        super().__init__()

        self.mode = mode
        self.fields = {}
        self.validation_options = {}

        layout = QVBoxLayout(self)

        self.form = QFormLayout()
        configure_operation_form(
            layout,
            self.form,
            mode,
        )

        layout.addLayout(self.form)

        self.recursive = QCheckBox("Include subdirectories")

        if mode == "single":
            self.add_path("source", "&Source document", "open")

            self.add_path(
                "reference",
                "&Reference document",
                "open",
                str(REFERENCE),
            )

            self.add_path("output", "&Output document (original filename)", "single-output")

        elif mode == "batch":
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

            self.form.addRow(self.recursive)

        elif mode == "analyze":
            self.add_path("source", "&Source document", "open")

        elif mode == "validate":
            self.add_path("source", "&Original document", "open")

            self.add_path(
                "converted",
                "&Converted document",
                "open",
            )

            self.add_validation_option(
                "sap_cover",
                "Allow recognized SAP cover normalization",
            )

            self.add_validation_option(
                "sap_toc",
                "Verify configured SAP heading hierarchy and TOC",
            )

            self.add_validation_option(
                "sap_overview",
                "Allow recognized SAP Overview picture normalization",
            )

            self.add_validation_option(
                "sap_records", "Allow verified SAP nested record-list conversion",
            )
            self.add_validation_option(
                "sap_story", "Verify Global Bike Story heading hierarchy",
            )
            self.add_validation_option(
                "sap_presentation", "Allow verified SAP presentation normalization",
            )

            note = QLabel(
                "Enable SAP-specific options only when the document "
                "was converted using those transformations."
            )

            note.setWordWrap(True)
            self.form.addRow(note)

        else:
            raise ValueError(f"Unsupported page: {mode}")

        if mode in ("single", "batch"):
            self.form.addRow("Profile", QLabel("SAP Case Study"))

        actions = QHBoxLayout()
        actions.addStretch()

        if mode in ("single", "batch"):
            dry = QPushButton("&Dry Run")

            dry.clicked.connect(lambda: self.path_feedback.submit(True))

            actions.addWidget(dry)

        run = QPushButton(ACTION_LABELS[mode])

        run.clicked.connect(lambda: self.path_feedback.submit(False))

        actions.addWidget(run)

        layout.addLayout(actions)
        layout.addStretch()

        self.path_feedback = PathFeedback(
            self,
            run,
            dry if mode in ("single", "batch") else None,
            actions,
        )

    def add_validation_option(self, key, label):
        checkbox = QCheckBox(label)

        checkbox.setAccessibleName(label)
        checkbox.setChecked(False)

        self.validation_options[key] = checkbox
        self.form.addRow(checkbox)

    def add_path(self, key, label, kind, default=""):
        edit = QLineEdit(default)

        edit.setAccessibleName(label.replace("&", ""))

        browse = QPushButton("Browse…")

        browse.setAccessibleName(f"Browse {label.replace('&', '').lower()}")

        browse.clicked.connect(lambda: self.choose(edit, kind))

        row = QWidget()
        layout = QHBoxLayout(row)

        layout.setContentsMargins(0, 0, 0, 0)

        layout.addWidget(edit, 1)
        layout.addWidget(browse)

        caption = QLabel(label)
        caption.setBuddy(edit)

        self.form.addRow(caption, row)
        self.fields[key] = edit

    def choose(self, edit, kind):
        start = str(Path(edit.text() or ".").expanduser().absolute())

        if kind == "single-output":
            source = Path(self.fields["source"].text().strip()).expanduser()
            if source.suffix.lower() != ".docx":
                self.fields["source"].setFocus()
                return
            initial = str(Path(edit.text()).expanduser().absolute().parent) if edit.text() else str(Path("output").absolute())
            directory = QFileDialog.getExistingDirectory(
                self, "Select output directory (original filename preserved)", initial
            )
            selected = str(Path(directory) / source.name) if directory else ""

        elif kind == "directory":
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

            if selected and not selected.lower().endswith(".docx"):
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
        values = {key: edit.text() for key, edit in self.fields.items()}

        values.update(
            {
                key: checkbox.isChecked()
                for key, checkbox in self.validation_options.items()
            }
        )

        self.requested.emit(
            self.mode,
            values,
            dry_run,
            self.recursive.isChecked(),
        )


class MainWindow(QMainWindow):
    def __init__(self, settings=None):
        super().__init__()

        self.settings = settings if settings is not None else create_settings()

        self.setWindowTitle("ADA Document Converter")
        self.resize(900, 680)

        self.worker = None

        central = QWidget()
        layout = QVBoxLayout(central)

        self.tabs = QTabWidget()

        self.tabs.setAccessibleName("Document operation")

        for mode, title in TABS.items():
            page = ConversionPage(mode)

            page.requested.connect(self.start_operation)

            self.tabs.addTab(page, title)

        self.workspace, results_layout = create_workspace(self.tabs)

        layout.addWidget(self.workspace, 1)

        # Subsequent processing and result widgets belong
        # to the lower workspace panel.
        layout = results_layout

        self.status = QLabel("Ready")

        configure_status(
            self.status,
            emphasis=True,
        )
        self.status.setWordWrap(True)
        self.status.setAccessibleName("Operation status")

        layout.addWidget(self.status)

        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setAccessibleName("Processing in progress")
        self.progress.hide()

        layout.addWidget(self.progress)

        self.batch_detail = QLabel()

        configure_status(self.batch_detail)
        self.batch_detail.setWordWrap(True)
        self.batch_detail.setAccessibleName("Batch processing details")
        self.batch_detail.hide()

        layout.addWidget(self.batch_detail)

        self.cancel_button = QPushButton("&Cancel Batch")
        self.cancel_button.setAccessibleName("Cancel batch")
        self.cancel_button.setToolTip("Stop after the active document finishes.")
        self.cancel_button.clicked.connect(self.cancel_batch)
        self.cancel_button.setEnabled(False)
        self.cancel_button.hide()

        cancel_actions = QHBoxLayout()
        cancel_actions.addStretch()
        cancel_actions.addWidget(self.cancel_button)

        layout.addLayout(cancel_actions)

        self.result_view = ResultsView()

        self.result_view.report_loaded.connect(self.status.setText)

        self.results = self.result_view.raw

        layout.addWidget(self.result_view, 1)

        self.setCentralWidget(central)

        self.appearance = AppearanceController(
            self,
            self.settings,
        )

        self.navigation = NavigationController(self)

        self.status_accessibility = StatusAccessibility(self)

        self.result_view.report_loaded.connect(
            self.status_accessibility.saved_report
        )

        restore_preferences(
            self,
            self.settings,
        )

    @Slot(str, object, bool, bool)
    def start_operation(self, mode, values, dry_run, recursive):
        if self.worker is not None:
            return

        self.tabs.setEnabled(False)
        self.navigation.set_busy(True)

        self.result_view.clear()
        self.result_view.setEnabled(False)
        self.status.setText("Processing…")

        self.progress.setRange(0, 0)
        self.progress.setValue(0)
        self.progress.show()

        is_batch = mode == "batch"

        self.batch_detail.clear()
        self.batch_detail.setVisible(is_batch)

        self.cancel_button.setVisible(is_batch)
        self.cancel_button.setEnabled(is_batch)

        self.worker = Worker(
            mode,
            values,
            dry_run=dry_run,
            recursive=recursive,
            parent=self,
        )

        self.worker.progress_changed.connect(self.show_progress)
        self.worker.completed.connect(self.show_result)
        self.worker.failed.connect(self.show_error)

        self.worker.finished.connect(self.operation_finished)
        self.worker.finished.connect(self.worker.deleteLater)

        self.worker.start()

        self.status_accessibility.start(
            mode,
            dry_run,
        )

    @Slot()
    def cancel_batch(self):
        if self.worker is None or self.worker.mode != "batch":
            return

        self.worker.request_cancel()

        self.cancel_button.setEnabled(False)

        self.status.setText(
            "Cancellation requested — " "the active document will finish safely."
        )

        self.status_accessibility.cancel_requested()

    @Slot(object)
    def show_progress(self, event):
        if self.worker is None or self.worker.mode != "batch":
            return

        phase = event["phase"]
        total = event["total"]
        processed = event["processed"]
        remaining = event["remaining"]
        current = event["current"]

        self.progress.setRange(0, max(total, 1))
        self.progress.setValue(processed)

        counts = " | ".join(
            f"{key.capitalize()}: {value}" for key, value in event["counts"].items()
        )

        details = [
            f"Processed: {processed}/{total} — " f"Remaining: {remaining}",
            counts,
        ]

        if current:
            label = (
                "Current document" if phase == "started" else "Last processed document"
            )

            details.append(f"{label}: {current}")

        self.batch_detail.setText("\n".join(details))

        if phase in ("finished", "cancelled"):
            self.cancel_button.setEnabled(False)

            message = (
                "Batch stopped — finalizing results…"
                if phase == "cancelled"
                else "Document processing finished — " "finalizing results…"
            )

        elif self.worker.cancel_event.is_set():
            message = (
                "Cancellation requested — " "the active document will finish safely."
            )

        else:
            message = f"Processing batch: {processed}/{total}"

        self.status.setText(message)

        self.status_accessibility.progress(
            self.progress.value(),
            self.progress.maximum(),
        )

    @Slot(str, object)
    def show_result(self, message, result):
        self.status.setText(message)

        try:
            self.result_view.set_result(result)

            self.status_accessibility.complete(message)

        except Exception as exc:
            self.show_error(f"Unable to display results: {exc}")

    @Slot(str)
    def show_error(self, message):
        self.status.setText("Operation failed")
        self.result_view.clear()
        self.results.setPlainText(message)

        self.status_accessibility.error(message)

    @Slot()
    def operation_finished(self):
        self.worker = None
        self.progress.hide()

        self.cancel_button.setEnabled(False)
        self.cancel_button.hide()
        self.batch_detail.hide()

        self.tabs.setEnabled(True)
        self.navigation.set_busy(False)
        self.result_view.setEnabled(True)

        self.status_accessibility.finish()

    def closeEvent(self, event):
        if self.worker is not None:
            self.status.setText("Processing is active; close after it completes.")

            event.ignore()

        else:
            try:
                save_preferences(
                    self,
                    self.settings,
                )

            except OSError as exc:
                QMessageBox.warning(
                    self,
                    "Unable to save preferences",
                    str(exc),
                )

            super().closeEvent(event)


def launch():
    app = QApplication(["ADA Document Converter"])

    window = MainWindow()
    window.show()

    return app.exec()
