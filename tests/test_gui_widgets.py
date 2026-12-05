import os

import pytest


pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6.QtCore import QEventLoop, QTimer
from PySide6.QtWidgets import QApplication

from docx_table_converter.gui import app


@pytest.fixture(scope="session")
def application():
    instance = QApplication.instance()

    if instance is None:
        instance = QApplication([])

    return instance


@pytest.fixture
def window(application):
    instance = app.MainWindow()

    yield instance

    instance.close()


def test_window_structure(window):
    assert window.tabs.count() == 2

    assert (
        window.tabs.tabText(0)
        == "Single document"
    )

    assert (
        window.tabs.tabText(1)
        == "Batch conversion"
    )

    assert window.results.isReadOnly()

    assert window.results.accessibleName()

    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        assert all(
            edit.accessibleName()
            for edit in page.fields.values()
        )


def test_background_operation(
    window,
    monkeypatch,
):
    def execute(*args, **kwargs):
        return (
            "Published — validation: REVIEW",
            {
                "validation": {
                    "status": "REVIEW"
                }
            },
        )

    monkeypatch.setattr(
        app, "execute", execute
    )

    window.start_operation(
        "single",
        {},
        False,
        False,
    )

    worker = window.worker

    assert worker is not None

    assert not window.tabs.isEnabled()

    loop = QEventLoop()

    timer = QTimer()

    timer.setSingleShot(True)

    timer.timeout.connect(loop.quit)

    worker.finished.connect(loop.quit)

    timer.start(5000)

    loop.exec()

    timer.stop()

    assert window.worker is None

    assert window.tabs.isEnabled()

    assert "REVIEW" in window.status.text()

    assert "REVIEW" in window.results.toPlainText()
