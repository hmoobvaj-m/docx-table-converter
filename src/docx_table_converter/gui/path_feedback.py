"""Accessible inline path feedback for Qt operation forms."""

from PySide6.QtCore import QObject, Qt, Slot
from PySide6.QtWidgets import QLabel, QPushButton

from .appearance import apply_feedback_color
from .layout import emphasize_feedback
from .path_validation import inspect_paths

PATH_HINTS = {
    "source": "Choose a Word document (.docx).",
    "reference": "Choose the reference document (.docx).",
    "output": "Browse for a folder. The original filename is kept.",
    "converted": "Choose the converted document (.docx).",
    "input_dir": "Choose the folder containing your documents.",
    "output_dir": "Choose a folder for converted documents.",
    "report_dir": "Choose a folder for reports.",
}

PREFIXES = {
    "valid": "Valid",
    "info": "Information",
    "warning": "Warning",
    "error": "Error",
}


class PathFeedback(QObject):
    def __init__(
        self,
        page,
        run_button,
        dry_button,
        actions,
    ):
        super().__init__(page)

        self.page = page
        self.run_button = run_button
        self.dry_button = dry_button

        self.labels = {}
        self.levels = {}
        self.touched = set()

        self.recheck_button = QPushButton("&Recheck Paths")

        self.recheck_button.setAccessibleName("Recheck document paths")

        self.recheck_button.clicked.connect(self.refresh)

        actions.insertWidget(0, self.recheck_button)

        for name, edit in page.fields.items():
            label = QLabel()

            label.setWordWrap(True)

            label.setTextFormat(Qt.TextFormat.PlainText)

            label.setAccessibleName(f"{edit.accessibleName()} validation")

            row, _ = page.form.getWidgetPosition(edit.parentWidget())

            if row < 0:
                raise RuntimeError(f"Unable to locate path field: {name}")

            page.form.insertRow(row + 1, "", label)

            self.labels[name] = label

            edit.textChanged.connect(self.refresh)
            edit.editingFinished.connect(self.refresh)

            edit.textEdited.connect(lambda text, name=name: self.mark_touched(name))

        self.refresh()

    def mark_touched(self, name):
        self.touched.add(name)
        self.refresh()

    def refresh_colors(self):
        for name, level in self.levels.items():
            apply_feedback_color(
                self.labels[name],
                level,
            )

    @Slot()
    def refresh(self):
        values = {name: edit.text() for name, edit in self.page.fields.items()}

        feedback = inspect_paths(
            self.page.mode,
            values,
        )

        for name, result in feedback.items():
            edit = self.page.fields[name]
            label = self.labels[name]

            if not values[name].strip() and name not in self.touched:
                level = "neutral"
                message = f"Required: {PATH_HINTS[name]}"

            else:
                level = result.level

                message = f"{PREFIXES[level]}: " f"{result.message}"

            self.levels[name] = level

            label.setText(message)

            emphasize_feedback(
                label,
                level,
            )

            edit.setAccessibleDescription(message)
            edit.setToolTip(message)

        self.refresh_colors()

        self.run_button.setEnabled(
            not any(result.blocks_run for result in feedback.values())
        )

        if self.dry_button is not None:
            self.dry_button.setEnabled(
                not any(result.blocks_dry_run for result in feedback.values())
            )

        return feedback

    def submit(self, dry_run):
        feedback = self.refresh()

        blocked = any(
            result.blocks_dry_run if dry_run else result.blocks_run
            for result in feedback.values()
        )

        if blocked:
            return

        self.page.submit(dry_run)
