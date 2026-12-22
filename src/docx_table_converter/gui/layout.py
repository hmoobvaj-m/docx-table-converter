"""Reusable native Qt layout and presentation helpers."""

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QFormLayout,
    QFrame,
    QHeaderView,
    QLabel,
    QScrollArea,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

OPERATION_INTROS = {
    "single": (
        "Convert tables to lists",
        "The SAP Case Study profile also adjusts formatting outside tables.",
    ),
    "batch": (
        "Convert tables in multiple documents",
        "The SAP Case Study profile also adjusts formatting outside tables.",
    ),
    "analyze": (
        "Document analysis",
        "Inspect document structure, table classifications, and drawing descriptions.",
    ),
    "validate": (
        "Document validation",
        "Compare original and converted documents to verify content preservation.",
    ),
}


def heading(text):
    label = QLabel(text)

    label.setWordWrap(True)
    label.setTextFormat(Qt.TextFormat.PlainText)

    font = label.font()
    font.setBold(True)

    if font.pointSizeF() > 0:
        font.setPointSizeF(font.pointSizeF() + 2)

    elif font.pixelSize() > 0:
        font.setPixelSize(font.pixelSize() + 3)

    label.setFont(font)

    return label


def configure_operation_form(layout, form, mode):
    title, description = OPERATION_INTROS[mode]

    layout.setContentsMargins(12, 10, 12, 10)
    layout.setSpacing(8)

    title_label = heading(title)
    title_label.setObjectName("operationHeading")

    description_label = QLabel(description)

    description_label.setWordWrap(True)
    description_label.setTextFormat(Qt.TextFormat.PlainText)

    layout.addWidget(title_label)
    layout.addWidget(description_label)

    form.setHorizontalSpacing(12)
    form.setVerticalSpacing(5)

    form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.WrapLongRows)

    form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)


def reset_panel_sizes(splitter):
    """Size operation forms according to their preferred dimensions."""
    operations = splitter.widget(0)
    results = splitter.widget(1)
    tabs = operations.widget()

    height = max(
        tabs.sizeHint().height(),
        tabs.minimumSizeHint().height(),
    )

    splitter.setSizes(
        [
            height,
            results.minimumHeight(),
        ]
    )


def create_workspace(tabs):
    splitter = QSplitter(Qt.Orientation.Vertical)

    splitter.setAccessibleName("Operation and results panels")

    splitter.setChildrenCollapsible(False)
    splitter.setHandleWidth(12)

    operations = QScrollArea()

    operations.setAccessibleName("Scrollable document operation forms")

    operations.setWidgetResizable(True)
    operations.setFrameShape(QFrame.Shape.NoFrame)

    operations.setMinimumHeight(120)
    operations.setWidget(tabs)

    results = QWidget()

    results.setAccessibleName("Document processing results panel")

    results.setMinimumHeight(160)

    layout = QVBoxLayout(results)

    layout.setContentsMargins(4, 6, 4, 4)
    layout.setSpacing(8)

    title = heading("Results")
    title.setObjectName("resultsHeading")

    layout.addWidget(title)

    splitter.addWidget(operations)
    splitter.addWidget(results)

    splitter.setStretchFactor(0, 0)
    splitter.setStretchFactor(1, 1)

    reset_panel_sizes(splitter)

    return splitter, layout


def configure_status(label, *, emphasis=False):
    label.setWordWrap(True)

    label.setTextFormat(Qt.TextFormat.PlainText)

    if emphasis:
        font = label.font()
        font.setBold(True)
        label.setFont(font)


def emphasize_feedback(label, level):
    font = label.font()

    font.setBold(level in ("warning", "error"))

    label.setFont(font)


def polish_result_table(table):
    header = table.horizontalHeader()

    header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)

    header.setDefaultAlignment(
        Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
    )

    header.setMinimumSectionSize(80)

    table.verticalHeader().setMinimumSectionSize(
        max(24, table.fontMetrics().height() + 10)
    )

    table.setAccessibleDescription(
        "Read-only results table. " "Use the arrow keys to navigate rows and columns."
    )
