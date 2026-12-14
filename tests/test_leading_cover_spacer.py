"""Regression tests for leading SAP cover spacer variants."""

from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.cover_layout import (
    fingerprint,
    leading_cover_spacer,
    normalize_cover,
    raw_text,
    spacer,
    w_tag,
)

from docx_table_converter.validator import (
    cover_wrappers,
    reading_sequence,
)

from test_cover_normalization_variants import document


def make_leading_spacer(variant):
    paragraph = etree.Element(w_tag("p"))

    paragraph.set(
        w_tag("rsidR"),
        "00123456",
    )

    props = etree.SubElement(
        paragraph,
        w_tag("pPr"),
    )

    if variant == "wm_iii":
        run_props = etree.SubElement(
            props,
            w_tag("rPr"),
        )

        etree.SubElement(
            run_props,
            w_tag("rStyle"),
        ).set(
            w_tag("val"),
            "Emphasis",
        )

        etree.SubElement(
            run_props,
            w_tag("i"),
        ).set(
            w_tag("val"),
            "0",
        )

    elif variant == "eam":
        etree.SubElement(
            props,
            w_tag("pStyle"),
        ).set(
            w_tag("val"),
            "Margin",
        )

    else:
        raise ValueError(
            f"Unknown variant: {variant}"
        )

    return paragraph


def document_with_spacer(variant):
    root = document("sd")

    body = root.find(w_tag("body"))

    paragraph = make_leading_spacer(variant)

    body.insert(0, paragraph)

    return root, paragraph


@pytest.mark.parametrize(
    "variant",
    ["wm_iii", "eam"],
)
def test_leading_spacer_normalization(variant):
    root, paragraph = document_with_spacer(
        variant
    )

    body = root.find(w_tag("body"))

    assert leading_cover_spacer(paragraph)
    assert spacer(paragraph)

    original = fingerprint(root)

    wrappers = cover_wrappers(body)

    assert len(wrappers) == 2
    assert fingerprint(root) == original

    before = deepcopy(body)

    before_wrappers = cover_wrappers(before)

    baseline = document("sd")

    baseline_report = normalize_cover(baseline)

    report = normalize_cover(root)

    assert report["cover_shapes_normalized"] == 2

    assert (
        report["cover_title_paragraphs_promoted"]
        == 2
    )

    assert (
        report["cover_spacer_paragraphs_removed"]
        == baseline_report[
            "cover_spacer_paragraphs_removed"
        ] + 1
    )

    assert paragraph.getparent() is None

    assert raw_text(body[0]) == "Example title"

    assert (
        reading_sequence(
            before,
            before_wrappers,
        )
        == reading_sequence(body, ())
    )

    assert not cover_wrappers(body)

    assert (
        fingerprint(root)
        == fingerprint(baseline)
    )


@pytest.mark.parametrize(
    "variant",
    ["wm_iii", "eam"],
)
@pytest.mark.parametrize(
    "mutation",
    [
        "text",
        "field",
        "bookmark",
        "attribute",
        "numbering",
        "wrong_position",
        "wrong_value",
    ],
)
def test_unsafe_leading_spacer_rejected(
    variant,
    mutation,
):
    root, paragraph = document_with_spacer(
        variant
    )

    body = root.find(w_tag("body"))

    props = paragraph.find(w_tag("pPr"))

    if mutation == "text":
        run = etree.SubElement(
            paragraph,
            w_tag("r"),
        )

        etree.SubElement(
            run,
            w_tag("t"),
        ).text = "Meaningful content"

    elif mutation == "field":
        etree.SubElement(
            paragraph,
            w_tag("fldSimple"),
        )

    elif mutation == "bookmark":
        etree.SubElement(
            paragraph,
            w_tag("bookmarkStart"),
        ).set(
            w_tag("id"),
            "1",
        )

    elif mutation == "attribute":
        paragraph.set(
            w_tag("unexpected"),
            "1",
        )

    elif mutation == "numbering":
        etree.SubElement(
            props,
            w_tag("numPr"),
        )

    elif mutation == "wrong_position":
        body.insert(
            0,
            etree.Element(w_tag("p")),
        )

    elif mutation == "wrong_value":
        if variant == "wm_iii":
            props.find(
                f"{w_tag('rPr')}/{w_tag('i')}"
            ).set(
                w_tag("val"),
                "1",
            )

        else:
            props.find(
                w_tag("pStyle")
            ).set(
                w_tag("val"),
                "UnknownStyle",
            )

    before = fingerprint(root)

    assert not leading_cover_spacer(paragraph)
    assert not spacer(paragraph)

    assert not cover_wrappers(body)

    assert fingerprint(root) == before

    with pytest.raises(
        ValueError,
        match="expected exactly two cover shapes",
    ):
        normalize_cover(root)

    assert fingerprint(root) == before
