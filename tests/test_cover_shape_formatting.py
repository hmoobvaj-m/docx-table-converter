"""Regression tests for formatting on SAP cover shape runs."""

from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.cover_layout import (
    fingerprint,
    normalize_cover,
    w_tag,
    xp,
)

from docx_table_converter.validator import (
    cover_wrappers,
    reading_sequence,
)

from test_cover_normalization_variants import document


def formatted_cover():
    root = document("sd")

    body = root.find(w_tag("body"))

    shape = body[0]
    run = shape.find(w_tag("r"))

    properties = etree.Element(w_tag("rPr"))

    run.insert(0, properties)

    fonts = etree.SubElement(
        properties,
        w_tag("rFonts"),
    )

    for attribute in (
        "ascii",
        "hAnsi",
        "cs",
    ):
        fonts.set(
            w_tag(attribute),
            "Arial",
        )

    for name in (
        "kern",
        "sz",
        "szCs",
    ):
        etree.SubElement(
            properties,
            w_tag(name),
        ).set(
            w_tag("val"),
            "28",
        )

    return root, properties


def test_outer_shape_formatting_preserved_content():
    root, _ = formatted_cover()

    before = deepcopy(root).find(w_tag("body"))

    wrappers = cover_wrappers(before)

    assert len(wrappers) == 2

    report = normalize_cover(root)

    body = root.find(w_tag("body"))

    assert report["cover_shapes_normalized"] == 2

    assert (
        report["cover_title_paragraphs_promoted"]
        == 2
    )

    assert (
        reading_sequence(before, wrappers)
        == reading_sequence(body, ())
    )

    assert not cover_wrappers(body)


@pytest.mark.parametrize(
    "mutation",
    [
        "wrong_parent",
        "child",
        "attribute",
        "text",
        "unknown_formatting",
        "invalid_number",
    ],
)
def test_unsupported_outer_formatting_rejected(mutation):
    root, properties = formatted_cover()

    body = root.find(w_tag("body"))

    fonts = properties.find(w_tag("rFonts"))

    if mutation == "wrong_parent":
        anchor = xp(
            root,
            ".//wp:anchor",
        )[0]

        anchor.append(fonts)

    elif mutation == "child":
        etree.SubElement(
            fonts,
            w_tag("noProof"),
        )

    elif mutation == "attribute":
        fonts.set(
            w_tag("unexpected"),
            "1",
        )

    elif mutation == "text":
        fonts.text = "Unexpected content"

    elif mutation == "unknown_formatting":
        etree.SubElement(
            properties,
            w_tag("vanish"),
        )

    elif mutation == "invalid_number":
        properties.find(
            w_tag("kern")
        ).set(
            w_tag("val"),
            "invalid",
        )

    before = fingerprint(root)

    with pytest.raises(
        ValueError,
        match="unrecognized Word markup outside text box",
    ):
        cover_wrappers(body)

    assert fingerprint(root) == before

    with pytest.raises(
        ValueError,
        match="unrecognized Word markup outside text box",
    ):
        normalize_cover(root)

    assert fingerprint(root) == before
