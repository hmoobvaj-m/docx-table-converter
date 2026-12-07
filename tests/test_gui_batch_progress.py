import os
from threading import Event
from time import monotonic

import pytest

pytest.importorskip("PySide6")

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from docx_table_converter.gui import app, tasks
from docx_table_converter.gui.results import build_sections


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

    instance = app.MainWindow(settings=settings)

    yield instance

    instance.close()


def wait_until(predicate, timeout=5):
    deadline = monotonic() + timeout

    while not predicate():
        if monotonic() >= deadline:
            pytest.fail("Timed out waiting for GUI state.")

        QTest.qWait(10)


def snapshot(
    phase,
    processed=0,
    *,
    current=None,
    cancelled=False,
):
    return {
        "phase": phase,
        "total": 2,
        "processed": processed,
        "remaining": 2 - processed,
        "current": current,
        "cancelled": cancelled,
        "counts": {
            "READY": 0,
            "CONVERTED": processed,
            "FAILED": 0,
            "SKIPPED": 0,
        },
    }


def cancelled_result():
    return {
        "profile": "sap-case-study",
        "discovered": 2,
        "processed": 1,
        "remaining": 1,
        "cancelled": True,
        "counts": {
            "READY": 0,
            "CONVERTED": 1,
            "FAILED": 0,
            "SKIPPED": 0,
        },
        "documents": [
            {
                "relative_path": "a.docx",
                "status": "CONVERTED",
                "published": True,
            },
        ],
    }


@pytest.mark.parametrize("dry_run", [False, True])
def test_batch_callback_forwarding(
    tmp_path,
    monkeypatch,
    dry_run,
):
    reference = tmp_path / "reference.docx"
    reference.write_bytes(b"reference")

    values = {
        "input_dir": str(tmp_path / "input"),
        "output_dir": str(tmp_path / "output"),
        "report_dir": str(tmp_path / "reports"),
        "reference": str(reference),
    }

    events = []
    cancellation = Event()

    def convert(**options):
        assert options["dry_run"] is dry_run
        assert options["recursive"] is True

        assert not options["cancel_requested"]()

        options["on_progress"](snapshot("discovered"))

        cancellation.set()

        assert options["cancel_requested"]()

        result = cancelled_result()

        if dry_run:
            result["counts"]["READY"] = 1
            result["counts"]["CONVERTED"] = 0

            result["documents"][0].update(
                status="READY",
                published=False,
            )

        return result

    monkeypatch.setattr(tasks, "run_batch", convert)

    message, result = tasks.execute(
        "batch",
        values,
        dry_run=dry_run,
        recursive=True,
        on_progress=events.append,
        cancel_requested=cancellation.is_set,
    )

    assert len(events) == 1
    assert events[0]["phase"] == "discovered"

    assert "cancelled" in message
    assert "1 of 2 processed" in message
    assert "1 remaining" in message

    assert result["cancelled"] is True


def test_graphical_cancellation(window, monkeypatch):
    release = Event()

    def execute(mode, values, **options):
        assert mode == "batch"

        progress = options["on_progress"]

        progress(
            snapshot(
                "started",
                current="a.docx",
            )
        )

        if not release.wait(5):
            raise RuntimeError("Test release timed out.")

        assert options["cancel_requested"]()

        progress(
            snapshot(
                "completed",
                1,
                current="a.docx",
            )
        )

        progress(
            snapshot(
                "cancelled",
                1,
                cancelled=True,
            )
        )

        return (
            "Batch cancelled — 1 of 2 processed, 1 remaining.",
            cancelled_result(),
        )

    monkeypatch.setattr(app, "execute", execute)

    assert window.cancel_button.isHidden()

    window.start_operation(
        "batch",
        {},
        False,
        True,
    )

    try:
        wait_until(lambda: window.progress.maximum() == 2)

        assert window.progress.value() == 0

        assert "a.docx" in window.batch_detail.text()
        assert window.cancel_button.isEnabled()

        assert not window.tabs.isEnabled()
        assert not window.result_view.isEnabled()

        window.cancel_button.click()

        assert not window.cancel_button.isEnabled()

        assert window.worker.cancel_event.is_set()

        assert "Cancellation requested" in window.status.text()

        # The active operation is allowed to finish.
        release.set()

        wait_until(lambda: window.worker is None)

        assert window.tabs.isEnabled()
        assert window.result_view.isEnabled()

        assert window.cancel_button.isHidden()
        assert window.progress.isHidden()

        assert "Batch cancelled" in window.status.text()

        assert window.result_view.data["cancelled"] is True

        assert window.result_view.data["remaining"] == 1

    finally:
        release.set()

        wait_until(lambda: window.worker is None)


def test_non_batch_operation(window, monkeypatch):
    def execute(mode, values, **options):
        assert mode == "analyze"

        assert "on_progress" not in options
        assert "cancel_requested" not in options

        return "Analysis complete", {
            "top_level_tables": 0,
        }

    monkeypatch.setattr(app, "execute", execute)

    window.start_operation(
        "analyze",
        {},
        False,
        False,
    )

    assert window.progress.maximum() == 0
    assert window.cancel_button.isHidden()

    wait_until(lambda: window.worker is None)

    assert window.status.text() == "Analysis complete"
    assert window.result_view.data["top_level_tables"] == 0


def test_cancelled_batch_summary():
    sections = build_sections(cancelled_result())

    summary = sections["Summary"][1]

    assert ("Discovered", "2") in summary
    assert ("Processed", "1") in summary
    assert ("Remaining", "1") in summary
    assert ("Cancelled", "Yes") in summary

    assert ("CONVERTED", "1") in summary
    assert ("FAILED", "0") in summary
