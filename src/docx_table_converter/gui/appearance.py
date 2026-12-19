"""Application appearance and keyboard-accessible workspace sizing."""

from PySide6.QtCore import QObject
from PySide6.QtGui import (
    QActionGroup,
    QColor,
    QKeySequence,
    QPalette,
)
from PySide6.QtWidgets import (
    QApplication,
    QLineEdit,
    QPushButton,
)

from .layout import reset_panel_sizes


MODES = {
    "system": "System",
    "light": "Light",
    "dark": "Dark",
}

THEMES = {
    "light": {
        "Window": "#f4f6f8",
        "WindowText": "#172033",
        "Base": "#ffffff",
        "AlternateBase": "#edf2f7",
        "Text": "#172033",
        "Button": "#e2e8f0",
        "ButtonText": "#172033",
        "Highlight": "#1d4ed8",
        "HighlightedText": "#ffffff",
        "ToolTipBase": "#ffffff",
        "ToolTipText": "#172033",
        "PlaceholderText": "#64748b",
        "Link": "#1d4ed8",
        "LinkVisited": "#6d28d9",
        "BrightText": "#991b1b",
        "Mid": "#8493a5",
        "disabled": "#64748b",
    },
    "dark": {
        "Window": "#1b2029",
        "WindowText": "#f1f5f9",
        "Base": "#252c36",
        "AlternateBase": "#2e3743",
        "Text": "#f1f5f9",
        "Button": "#323b49",
        "ButtonText": "#f1f5f9",
        "Highlight": "#2563eb",
        "HighlightedText": "#ffffff",
        "ToolTipBase": "#252c36",
        "ToolTipText": "#f1f5f9",
        "PlaceholderText": "#94a3b8",
        "Link": "#93c5fd",
        "LinkVisited": "#c4b5fd",
        "BrightText": "#fca5a5",
        "Mid": "#64748b",
        "disabled": "#94a3b8",
    },
}

FEEDBACK_COLORS = {
    "light": {
        "valid": "#166534",
        "info": "#1e40af",
        "warning": "#92400e",
        "error": "#991b1b",
    },
    "dark": {
        "valid": "#86efac",
        "info": "#93c5fd",
        "warning": "#fcd34d",
        "error": "#fca5a5",
    },
}


def normalize_mode(value):
    if isinstance(value, str) and value in MODES:
        return value

    return "system"


def build_palette(mode):
    colors = THEMES[mode]

    palette = QPalette(
        QColor(colors["Button"]),
        QColor(colors["Window"]),
    )

    for name, value in colors.items():
        if name == "disabled":
            continue

        role = getattr(QPalette.ColorRole, name)

        palette.setColor(
            role,
            QColor(value),
        )

    if hasattr(QPalette.ColorRole, "Accent"):
        palette.setColor(
            QPalette.ColorRole.Accent,
            QColor(colors["Highlight"]),
        )

    for role in (
        QPalette.ColorRole.WindowText,
        QPalette.ColorRole.Text,
        QPalette.ColorRole.ButtonText,
    ):
        palette.setColor(
            QPalette.ColorGroup.Disabled,
            role,
            QColor(colors["disabled"]),
        )

    return palette


def apply_appearance(application, mode):
    mode = normalize_mode(mode)

    current = normalize_mode(application.property("adaAppearance"))

    if mode == current:
        return mode

    if mode == "system":
        original_style = application.property("adaSystemStyle")

        if original_style:
            application.setStyle(original_style)

        # Remove explicit palette overrides so Qt can
        # resolve colors from the platform theme.
        application.setPalette(QPalette())

    else:
        if current == "system":
            application.setProperty(
                "adaSystemStyle",
                application.style().objectName(),
            )

        if application.style().objectName().lower() != "fusion":
            application.setStyle("Fusion")

        application.setPalette(build_palette(mode))

    application.setProperty(
        "adaAppearance",
        mode,
    )

    return mode


def apply_feedback_color(label, level):
    application = QApplication.instance()

    mode = normalize_mode(application.property("adaAppearance"))

    color = FEEDBACK_COLORS.get(
        mode,
        {},
    ).get(level)

    palette = QPalette()

    if color is not None:
        for group in (
            QPalette.ColorGroup.Active,
            QPalette.ColorGroup.Inactive,
        ):
            palette.setColor(
                group,
                QPalette.ColorRole.WindowText,
                QColor(color),
            )

    # An empty palette restores inherited colors in
    # System mode and for neutral feedback.
    label.setPalette(palette)


def configure_controls(window):
    for edit in window.findChildren(QLineEdit):
        edit.setTextMargins(4, 2, 4, 2)

        edit.setMinimumHeight(
            max(
                edit.minimumHeight(),
                edit.sizeHint().height() + 4,
            )
        )

    for button in window.findChildren(QPushButton):
        button.setMinimumHeight(
            max(
                button.minimumHeight(),
                button.sizeHint().height() + 4,
            )
        )


def resize_workspace(splitter, delta):
    sizes = splitter.sizes()

    if len(sizes) != 2:
        return

    total = sum(sizes)

    if total < 2:
        return

    operations = max(
        1,
        min(total - 1, sizes[0] + delta),
    )

    splitter.setSizes(
        [
            operations,
            total - operations,
        ]
    )


class AppearanceController(QObject):
    def __init__(self, window, settings):
        super().__init__(window)

        self.window = window
        self.application = QApplication.instance()

        self.menu = window.menuBar().addMenu("&View")

        appearance = self.menu.addMenu("&Appearance")

        self.group = QActionGroup(self)
        self.group.setExclusive(True)

        self.actions = {}

        for mode, title in MODES.items():
            action = appearance.addAction(title)
            action.setCheckable(True)

            self.group.addAction(action)

            action.triggered.connect(lambda checked, mode=mode: self.select(mode))

            self.actions[mode] = action

        self.menu.addSeparator()

        self.expand_operations = self.menu.addAction("Expand Operation Panel")

        self.expand_operations.setShortcut(QKeySequence("Ctrl+Alt+Down"))

        self.expand_operations.triggered.connect(
            lambda: resize_workspace(
                window.workspace,
                48,
            )
        )

        self.expand_results = self.menu.addAction("Expand Results Panel")

        self.expand_results.setShortcut(QKeySequence("Ctrl+Alt+Up"))

        self.expand_results.triggered.connect(
            lambda: resize_workspace(
                window.workspace,
                -48,
            )
        )

        self.reset_panels = self.menu.addAction("Reset Panel Sizes")

        self.reset_panels.triggered.connect(
            lambda: reset_panel_sizes(window.workspace)
        )

        self.select(
            settings.value(
                "appearance/mode",
                "system",
            )
        )

        configure_controls(window)

    def select(self, mode):
        self.mode = apply_appearance(
            self.application,
            mode,
        )

        self.actions[self.mode].setChecked(True)

        for index in range(self.window.tabs.count()):
            page = self.window.tabs.widget(index)

            page.path_feedback.refresh_colors()
