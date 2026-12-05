import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.formatting import (
    normalize_generated_lists,
    reference_profile,
    xp,
)

from docx_table_converter.converter import signature


@pytest.fixture
def reference_styles():
    return etree.fromstring(f"""
        <w:styles xmlns:w="{NS['w']}">
            <w:docDefaults>
                <w:rPrDefault>
                    <w:rPr>
                        <w:sz w:val="24"/>
                        <w:szCs w:val="24"/>
                    </w:rPr>
                </w:rPrDefault>
                <w:pPrDefault>
                    <w:pPr>
                        <w:spacing w:after="160"
                            w:line="278"
                            w:lineRule="auto"/>
                    </w:pPr>
                </w:pPrDefault>
            </w:docDefaults>

            <w:style w:type="paragraph"
                w:styleId="Normal">
                <w:rPr>
                    <w:rFonts w:ascii="Arial"
                        w:hAnsi="Arial"/>
                </w:rPr>
            </w:style>

            <w:style w:type="paragraph"
                w:styleId="ListParagraph">
                <w:basedOn w:val="Normal"/>
                <w:pPr>
                    <w:contextualSpacing/>
                </w:pPr>
            </w:style>
        </w:styles>
    """)


@pytest.fixture
def document():
    return etree.fromstring(f"""
        <w:document xmlns:w="{NS['w']}">
            <w:body>
                <w:p>
                    <w:pPr>
                        <w:pStyle w:val="Heading2Cover"/>
                        <w:numPr>
                            <w:ilvl w:val="0"/>
                            <w:numId w:val="10"/>
                        </w:numPr>
                    </w:pPr>
                    <w:r>
                        <w:t>Product</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:pPr>
                        <w:pStyle w:val="Margin"/>
                        <w:numPr>
                            <w:ilvl w:val="0"/>
                            <w:numId w:val="11"/>
                        </w:numPr>
                        <w:spacing w:before="0"
                            w:after="0"/>
                        <w:jc w:val="right"/>
                    </w:pPr>
                    <w:r>
                        <w:rPr>
                            <w:i/>
                            <w:sz w:val="16"/>
                        </w:rPr>
                        <w:t>USD</w:t>
                        <w:br/>
                        <w:t>001</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:pPr>
                        <w:numPr>
                            <w:numId w:val="2"/>
                        </w:numPr>
                    </w:pPr>
                    <w:r>
                        <w:t>Existing list</w:t>
                    </w:r>
                </w:p>
            </w:body>
        </w:document>
    """)


def test_reference_profile(reference_styles):
    profile = reference_profile(reference_styles)

    assert profile["fonts"][w_tag("ascii")] == "Arial"

    assert profile["sizes"]["sz"] == "24"

    assert profile["spacing"][w_tag("line")] == "278"


def test_format_generated_lists(reference_styles, document):
    styles = etree.Element(w_tag("styles"))

    before_text = xp(document, ".//w:t/text()")

    before_num = [etree.tostring(n) for n in xp(document, ".//w:numPr")]

    existing = etree.tostring(xp(document, "./w:body/w:p")[-1])

    report = normalize_generated_lists(
        document,
        styles,
        reference_styles,
        {10, 11},
    )

    assert report["formatted_list_paragraphs"] == 2
    assert report["list_style_id"] == "ListParagraph"

    assert xp(document, ".//w:t/text()") == before_text

    assert [etree.tostring(n) for n in xp(document, ".//w:numPr")] == before_num

    assert etree.tostring(xp(document, "./w:body/w:p")[-1]) == existing

    assert xp(
        document,
        ".//w:r/w:rPr/w:sz/@w:val",
    ) == ["24"]

    assert len(xp(document, ".//w:r/w:rPr/w:b")) == 1

    assert len(xp(document, ".//w:r/w:rPr/w:i")) == 1

    assert len(xp(document, ".//w:br")) == 1


def test_style_collision(reference_styles, document):
    styles = etree.fromstring(etree.tostring(reference_styles))

    before = [etree.tostring(s) for s in styles]

    report = normalize_generated_lists(
        document,
        styles,
        reference_styles,
        {10},
    )

    assert report["list_style_id"] == "ADAListParagraph"

    assert [etree.tostring(s) for s in list(styles)[:-1]] == before


def test_skip_symbol_paragraph(reference_styles, document):
    p = xp(document, "./w:body/w:p")[1]

    etree.SubElement(
        p.find(w_tag("r")),
        w_tag("sym"),
    )

    before = etree.tostring(p)

    styles = etree.Element(w_tag("styles"))

    report = normalize_generated_lists(
        document,
        styles,
        reference_styles,
        {10, 11},
    )

    assert report["formatted_list_paragraphs"] == 1
    assert report["skipped_list_paragraphs"] == 1

    assert etree.tostring(p) == before


def test_no_generated_lists(reference_styles, document):
    styles = etree.Element(w_tag("styles"))

    before = etree.tostring(document)

    report = normalize_generated_lists(
        document,
        styles,
        reference_styles,
        {99},
    )

    assert report["formatted_list_paragraphs"] == 0
    assert etree.tostring(document) == before
    assert len(styles) == 0
