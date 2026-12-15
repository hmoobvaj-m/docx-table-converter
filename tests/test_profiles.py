import pytest
from docx import Document

from docx_table_converter import (
    converter,
    profiles,
    validator,
)
from docx_table_converter.constants import NS


@pytest.fixture
def case(tmp_path, monkeypatch):
    def classify(table):
        text = "".join(
            table.xpath(
                ".//w:t/text()",
                namespaces=NS,
            )
        )

        if text == "Cover":
            kind = "SAP_COVER_PAGE"

        elif (
            text == "Process Overview"
            or text.endswith("Challenge")
        ):
            kind = "SAP_SECTION_LAYOUT"

        elif text.startswith("Step "):
            kind = "SAP_INSTRUCTIONAL_LAYOUT"

        else:
            kind = "UNKNOWN"

        return {"kind": kind}

    monkeypatch.setattr(
        profiles,
        "classify_table",
        classify,
    )

    def make(*titles, nested=False):
        path = tmp_path / "source.docx"
        doc = Document()

        for title in titles:
            cell = doc.add_table(
                rows=1,
                cols=1,
            ).cell(0, 0)

            p = cell.paragraphs[0]
            p.text = title

            if title != "Cover":
                p.style = "Heading 1"

        if nested:
            cell.add_table(
                rows=1,
                cols=1,
            )

        doc.save(path)

        return path

    return make


@pytest.mark.parametrize(
    "steps",
    [1, 3],
)
def test_plan(case, steps):
    source = case(
        "Cover",
        "Process Overview",
        *(
            f"Step {i}: Example"
            for i in range(1, steps + 1)
        ),
        "SD Challenge",
    )

    plan = profiles.plan_profile(source)

    assert plan.tables == tuple(
        range(1, steps + 4)
    )

    assert len(plan.sections) == steps + 2
    assert all(
        plan.conversion_options().values()
    )

    assert plan.validation_options() == {
        "sap_cover": True,
        "sap_toc": True,
        "sap_presentation": True,
    }


@pytest.mark.parametrize(
    "titles,nested",
    [
        (
            (
                "Cover",
                "Process Overview",
                "Unknown",
                "SD Challenge",
            ),
            False,
        ),
        (
            (
                "Cover",
                "Process Overview",
                "Step 2: Example",
                "SD Challenge",
            ),
            False,
        ),
        (
            (
                "Cover",
                "Process Overview",
                "Step 1: Example",
                "SD Challenge",
            ),
            True,
        ),
        (
            (
                "Cover",
                "Process Overview",
                "SD Challenge",
            ),
            False,
        ),
    ],
)
def test_reject(case, titles, nested):
    with pytest.raises(ValueError):
        profiles.plan_profile(
            case(*titles, nested=nested)
        )


@pytest.fixture
def staged(case, tmp_path, monkeypatch):
    source = case(
        "Cover",
        "Process Overview",
        "Step 1: Example",
        "SD Challenge",
    )

    reference = tmp_path / "reference.docx"
    reference.write_bytes(source.read_bytes())

    output = tmp_path / "output.docx"

    def convert(
        src,
        ref,
        destination,
        selected,
        **options,
    ):
        assert src == source
        assert ref == reference

        assert selected == [1, 2, 3, 4]

        assert options == (
            profiles.plan_profile(source)
            .conversion_options()
        )

        assert not output.exists()

        destination.write_bytes(
            b"staged output"
        )

        return {
            "converted_tables": 4,
        }

    monkeypatch.setattr(
        converter,
        "convert",
        convert,
    )

    return source, reference, output


@pytest.mark.parametrize(
    "valid",
    [True, False],
)
def test_publication(
    staged,
    monkeypatch,
    valid,
):
    source, reference, output = staged

    original = source.read_bytes()

    def validate(
        src,
        temporary,
        **options,
    ):
        assert src == source

        assert (
            temporary.read_bytes()
            == b"staged output"
        )

        assert options == {
            "sap_cover": True,
            "sap_toc": True,
            "sap_presentation": True,
        }

        assert not output.exists()

        return {
            "integrity_passed": valid,
            "counts": {
                "PASS": int(valid),
                "FAIL": int(not valid),
                "REVIEW": 1,
            },
            "checks": [
                {
                    "name": "Test check",
                    "status": (
                        "PASS" if valid else "FAIL"
                    ),
                },
            ],
        }

    monkeypatch.setattr(
        validator,
        "validate",
        validate,
    )

    if valid:
        result = profiles.run_profile(
            source,
            reference,
            output,
        )

        assert (
            output.read_bytes()
            == b"staged output"
        )

        assert (
            result["validation"]["converted"]
            == str(output)
        )

        assert result["output"] == str(output)

    else:
        with pytest.raises(
            profiles.ProfileValidationError,
            match="Test check",
        ):
            profiles.run_profile(
                source,
                reference,
                output,
            )

        assert not output.exists()

    assert source.read_bytes() == original
    assert reference.read_bytes() == original

    assert not list(
        output.parent.glob(".ada-*")
    )


def test_existing_output(staged):
    source, reference, output = staged

    output.write_bytes(
        b"original output"
    )

    with pytest.raises(FileExistsError):
        profiles.run_profile(
            source,
            reference,
            output,
        )

    assert (
        output.read_bytes()
        == b"original output"
    )


def test_publication_race(
    staged,
    monkeypatch,
):
    source, reference, output = staged

    def validate(*args, **kwargs):
        output.write_bytes(
            b"other writer"
        )

        return {
            "integrity_passed": True,
            "counts": {"FAIL": 0},
            "checks": [],
        }

    monkeypatch.setattr(
        validator,
        "validate",
        validate,
    )

    with pytest.raises(FileExistsError):
        profiles.run_profile(
            source,
            reference,
            output,
        )

    assert (
        output.read_bytes()
        == b"other writer"
    )

    assert not list(
        output.parent.glob(".ada-*")
    )


def cli_args():
    return [
        "source.docx",
        "--reference", "reference.docx",
        "--output", "output.docx",
    ]


def test_cli_profile(
    monkeypatch,
    capsys,
):
    def run(
        source,
        reference,
        output,
        *,
        profile,
    ):
        assert str(source) == "source.docx"
        assert str(reference) == "reference.docx"
        assert str(output) == "output.docx"

        assert profile == profiles.PROFILE_NAME

        return {
            "tables": [1, 2, 3, 4],
            "output": str(output),
            "validation": {
                "counts": {
                    "PASS": 23,
                    "FAIL": 0,
                    "REVIEW": 3,
                },
                "checks": [],
            },
        }

    monkeypatch.setattr(
        profiles,
        "run_profile",
        run,
    )

    assert converter.main(
        cli_args()
        + [
            "--profile",
            profiles.PROFILE_NAME,
        ]
    ) == 0

    assert (
        "Converted tables: 4"
        in capsys.readouterr().out
    )


@pytest.mark.parametrize(
    "extra",
    [
        ["--tables", "1"],
        ["--normalize-cover"],
        ["--update-toc"],
    ],
)
def test_cli_conflicts(extra):
    with pytest.raises(SystemExit) as exc:
        converter.main(
            cli_args()
            + [
                "--profile",
                profiles.PROFILE_NAME,
            ]
            + extra
        )

    assert exc.value.code == 2


def test_cli_selection_required():
    with pytest.raises(SystemExit) as exc:
        converter.main(cli_args())

    assert exc.value.code == 2
