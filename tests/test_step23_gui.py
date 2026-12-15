import pytest
from docx_table_converter.gui import tasks
from docx_table_converter.gui.path_validation import inspect_paths


@pytest.mark.parametrize("bad_name", ["different.docx", "SOURCE.docx"])
def test_single_filename_exact_match(tmp_path, bad_name):
    source = tmp_path / "source.docx"
    reference = tmp_path / "reference.docx"
    source.touch()
    reference.touch()
    out = tmp_path / "converted"
    out.mkdir()
    values = {"source": str(source), "reference": str(reference), "output": str(out / bad_name)}
    assert inspect_paths("single", values)["output"].blocks_dry_run
    with pytest.raises(ValueError, match="filename must exactly match"):
        tasks.execute("single", values, dry_run=True)


@pytest.mark.parametrize("key", ["sap_records", "sap_story", "sap_presentation"])
@pytest.mark.parametrize("value,expected", [(None,False),(True,True),(False,False),("true",False),(1,False)])
def test_authorizations_are_explicit_booleans(tmp_path, monkeypatch, key, value, expected):
    source = tmp_path / "source.docx"
    converted = tmp_path / "converted.docx"
    source.touch()
    converted.touch()
    values = {"source": str(source), "converted": str(converted)}
    if value is not None:
        values[key] = value
    seen = []
    def validate(src, dst, **options):
        seen.append(options)
        return {"status":"REVIEW", "counts":{"PASS":1,"FAIL":0,"REVIEW":1}}
    monkeypatch.setattr(tasks, "validate", validate)
    tasks.execute("validate", values)
    assert seen[0][key] is expected
    assert all(not flag for name, flag in seen[0].items() if name != key)
