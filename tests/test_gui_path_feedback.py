import os

import pytest

pytest.importorskip("PySide6")

os.environ.setdefault(
    "QT_QPA_PLATFORM",
    "offscreen",
)

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication

from docx_table_converter.gui import app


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


def page_for(window, mode):
    for index in range(window.tabs.count()):
        page = window.tabs.widget(index)

        if page.mode == mode:
            return page

    raise AssertionError(f"Missing operation page: {mode}")


def test_analyze_feedback(window, tmp_path):
    page = page_for(window, "analyze")
    feedback = page.path_feedback

    assert not feedback.run_button.isEnabled()

    source = tmp_path / "source.docx"
    source.touch()

    page.fields["source"].setText(str(source))

    assert feedback.run_button.isEnabled()

    assert "Valid:" in feedback.labels["source"].text()

    assert "Valid:" in (page.fields["source"].accessibleDescription())


def test_single_output_collision(window, tmp_path):
    page = page_for(window, "single")
    feedback = page.path_feedback

    source = tmp_path / "source.docx"
    reference = tmp_path / "reference.docx"
    output = tmp_path / "converted" / "source.docx"
    output.parent.mkdir()

    for path in (source, reference, output):
        path.touch()

    page.fields["source"].setText(str(source))
    page.fields["reference"].setText(str(reference))
    page.fields["output"].setText(str(output))

    assert not feedback.run_button.isEnabled()
    assert feedback.dry_button.isEnabled()

    assert "Warning:" in (feedback.labels["output"].text())

    requests = []

    page.requested.disconnect(window.start_operation)

    page.requested.connect(lambda *args: requests.append(args))

    feedback.dry_button.click()

    assert len(requests) == 1
    assert requests[0][0] == "single"
    assert requests[0][2] is True

    (tmp_path / "new").mkdir()
    page.fields["output"].setText(str(tmp_path / "new" / "source.docx"))

    assert feedback.run_button.isEnabled()


def test_batch_directory_validation(window, tmp_path):
    page = page_for(window, "batch")
    feedback = page.path_feedback

    root = tmp_path / "input"
    root.mkdir()

    reference = tmp_path / "reference.docx"
    reference.touch()

    page.fields["input_dir"].setText(str(root))

    page.fields["reference"].setText(str(reference))

    page.fields["output_dir"].setText(str(tmp_path / "output"))

    page.fields["report_dir"].setText(str(tmp_path / "reports"))

    assert feedback.run_button.isEnabled()
    assert feedback.dry_button.isEnabled()

    assert "Information:" in (feedback.labels["output_dir"].text())

    page.fields["output_dir"].setText(str(root / "output"))

    assert not feedback.run_button.isEnabled()
    assert not feedback.dry_button.isEnabled()

    assert "overlap" in (feedback.labels["output_dir"].text())

    page.fields["output_dir"].setText(str(tmp_path / "output"))

    page.fields["input_dir"].setText(str(reference))

    assert not feedback.run_button.isEnabled()

    assert "existing directory" in (feedback.labels["input_dir"].text())


def test_recheck_and_stale_path(window, tmp_path):
    page = page_for(window, "analyze")
    feedback = page.path_feedback

    source = tmp_path / "source.docx"
    source.touch()

    page.fields["source"].setText(str(source))

    assert feedback.run_button.isEnabled()

    requests = []

    page.requested.disconnect(window.start_operation)

    page.requested.connect(lambda *args: requests.append(args))

    source.unlink()

    # Submission must recheck the filesystem.
    feedback.run_button.click()

    assert requests == []
    assert not feedback.run_button.isEnabled()

    source.touch()

    feedback.recheck_button.click()

    assert feedback.run_button.isEnabled()

    feedback.run_button.click()

    assert len(requests) == 1
    assert requests[0][0] == "analyze"
