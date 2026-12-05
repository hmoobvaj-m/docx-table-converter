import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.section_formatting import (
    normalize_sections,
    xp,
)


@pytest.fixture
def styles():
    return etree.fromstring(f'''
        <w:styles xmlns:w="{NS['w']}">
            <w:docDefaults>
                <w:pPrDefault>
                    <w:pPr>
                        <w:spacing w:after="160"/>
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
                w:styleId="Heading1">
                <w:pPr>
                    <w:spacing
                        w:before="360"
                        w:after="80"/>
                    <w:outlineLvl w:val="0"/>
                </w:pPr>
                <w:rPr>
                    <w:sz w:val="52"/>
                    <w:szCs w:val="40"/>
                </w:rPr>
            </w:style>

            <w:style w:type="paragraph"
                w:styleId="Heading2">
                <w:pPr>
                    <w:spacing
                        w:before="160"
                        w:after="80"/>
                    <w:outlineLvl w:val="1"/>
                </w:pPr>
                <w:rPr>
                    <w:sz w:val="36"/>
                    <w:szCs w:val="32"/>
                </w:rPr>
            </w:style>
        </w:styles>
    ''')


@pytest.fixture
def document():
    return etree.fromstring(f'''
        <w:document xmlns:w="{NS['w']}">
            <w:body>
                <w:p>
                    <w:pPr>
                        <w:pStyle w:val="Heading1Cover"/>
                        <w:outlineLvl w:val="0"/>
                    </w:pPr>
                    <w:r>
                        <w:t>Example case study</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:pPr>
                        <w:pageBreakBefore/>
                    </w:pPr>
                </w:p>

                <w:p>
                    <w:pPr>
                        <w:pStyle w:val="Heading1"/>
                    </w:pPr>
                    <w:bookmarkStart
                        w:id="1"
                        w:name="StepBookmark"/>
                    <w:r>
                        <w:t>Step 1: Create Customer</w:t>
                    </w:r>
                    <w:bookmarkEnd w:id="1"/>
                </w:p>

                <w:p>
                    <w:r>
                        <w:t>Task Create customer.</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:r>
                        <w:t>Short Description Use SAP.</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:r>
                        <w:t>Name (Position) Employee</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:pPr>
                        <w:ind w:left="470"/>
                        <w:jc w:val="right"/>
                    </w:pPr>
                    <w:r>
                        <w:rPr><w:b/></w:rPr>
                        <w:t>Time</w:t>
                    </w:r>
                    <w:r>
                        <w:t xml:space="preserve"> 10 min</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:pPr>
                        <w:spacing w:after="0"/>
                    </w:pPr>
                </w:p>

                <w:p>
                    <w:r>
                        <w:t>Original instruction.</w:t>
                    </w:r>
                </w:p>
            </w:body>
        </w:document>
    ''')


def test_normalize_sections(document, styles):
    before_styles = etree.tostring(styles)

    expression = (
        "//w:t | //w:bookmarkStart | "
        "//w:bookmarkEnd | //w:pageBreakBefore"
    )

    before = [
        etree.tostring(n)
        for n in xp(document, expression)
    ]

    assert normalize_sections(
        document, styles, styles
    ) == {
        "section_titles_normalized": 1,
        "section_headings_normalized": 1,
        "section_times_aligned": 1,
        "section_metadata_spacers_removed": 1,
    }

    assert xp(
        document, "//w:pPr/w:pStyle/@w:val"
    ) == ["Heading1", "Heading2"]

    assert xp(
        document, "//w:r/w:rPr/w:sz/@w:val"
    ) == ["52", "36"]

    assert xp(
        document, "//w:pPr/w:jc/@w:val"
    ) == ["left"]

    assert not xp(
        document, "//w:pPr/w:ind"
    )

    assert [
        etree.tostring(n)
        for n in xp(document, expression)
    ] == before

    assert etree.tostring(styles) == before_styles


def test_idempotent(document, styles):
    normalize_sections(
        document, styles, styles
    )

    before = etree.tostring(document)

    assert not any(
        normalize_sections(
            document, styles, styles
        ).values()
    )

    assert etree.tostring(document) == before


def test_preserve_unsafe_heading(document, styles):
    heading = xp(
        document,
        "//w:p[w:pPr/w:pStyle[@w:val='Heading1']]",
    )[0]

    etree.SubElement(
        heading.find(w_tag("r")),
        w_tag("sym"),
    )

    before = etree.tostring(heading)

    assert normalize_sections(
        document, styles, styles
    )["section_headings_normalized"] == 0

    assert etree.tostring(heading) == before


def test_preserve_bookmarked_spacer(document, styles):
    p = xp(
        document, "./w:body/w:p"
    )[-2]

    etree.SubElement(
        p,
        w_tag("bookmarkStart"),
        {
            w_tag("id"): "2",
            w_tag("name"): "PreserveSpacer",
        },
    )

    etree.SubElement(
        p,
        w_tag("bookmarkEnd"),
        {w_tag("id"): "2"},
    )

    before = etree.tostring(p)

    assert normalize_sections(
        document, styles, styles
    )["section_metadata_spacers_removed"] == 0

    assert etree.tostring(p) == before


def test_reject_remaining_tables(document, styles):
    etree.SubElement(
        document.find(w_tag("body")),
        w_tag("tbl"),
    )

    before = etree.tostring(document)

    with pytest.raises(
        ValueError,
        match="table-free",
    ):
        normalize_sections(
            document, styles, styles
        )

    assert etree.tostring(document) == before
