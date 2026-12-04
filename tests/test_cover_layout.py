import pytest
from lxml import etree

from docx_table_converter.constants import w_tag
from docx_table_converter.cover_layout import (
    NAMESPACES,
    WPS,
    normalize_cover,
    xp,
)


def rectangle(name, color, content=""):
    modern = f"<wps:txbx>{content}</wps:txbx>" if content else ""

    legacy = f"<v:textbox>{content}</v:textbox>" if content else ""

    return f"""
        <w:p><w:r><mc:AlternateContent>
            <mc:Choice Requires="wps">
                <w:drawing><wp:anchor>
                    <wp:wrapNone/>
                    <wp:docPr id="1" name="{name}"/>
                    <a:graphic>
                        <a:graphicData uri="{WPS}">
                            <wps:wsp>
                                <wps:spPr>
                                    <a:prstGeom prst="rect"/>
                                    <a:solidFill>
                                        <a:srgbClr val="{color}"/>
                                    </a:solidFill>
                                </wps:spPr>
                                {modern}
                            </wps:wsp>
                        </a:graphicData>
                    </a:graphic>
                </wp:anchor></w:drawing>
            </mc:Choice>
            <mc:Fallback>
                <w:pict>
                    <v:rect id="{name}" fillcolor="#{color}">
                        {legacy}
                    </v:rect>
                </w:pict>
            </mc:Fallback>
        </mc:AlternateContent></w:r></w:p>
    """


def paragraph(value, style, numbered=False):
    numbering = (
        """
        <w:numPr>
            <w:ilvl w:val="0"/>
            <w:numId w:val="10"/>
        </w:numPr>
    """
        if numbered
        else ""
    )

    return f"""
        <w:p>
            <w:pPr>
                <w:pStyle w:val="{style}"/>
                {numbering}
            </w:pPr>
            <w:r><w:t>{value}</w:t></w:r>
        </w:p>
    """


@pytest.fixture
def cover():
    namespaces = " ".join(
        f'xmlns:{prefix}="{uri}"' for prefix, uri in NAMESPACES.items()
    )

    content = (
        "<w:txbxContent><w:p/>"
        + paragraph(
            "Example case study",
            "Heading1Cover",
        )
        + paragraph(
            "Original description",
            "Text1Cover",
        )
        + "<w:p/></w:txbxContent>"
    )

    return etree.fromstring(f"""
        <w:document {namespaces}>
            <w:body>
                <w:p/>
                {rectangle("Rectangle 2", "D8D8D8", content)}
                {rectangle("Rectangle 3", "943634")}
                <w:p/>
                {paragraph("Product", "Heading2Cover", True)}
                {paragraph("Example value", "Text2Cover")}
                {paragraph("MOTIVATION", "Heading2Cover")}
                {paragraph("PREREQUISITES", "Heading2Cover")}
                {paragraph("NOTES", "Heading2Cover")}
                <w:p/>
                <w:p>
                    <w:r><w:br w:type="page"/></w:r>
                </w:p>
                <w:tbl/>
            </w:body>
        </w:document>
    """)


def test_normalize_cover(cover):
    body = cover.find(w_tag("body"))

    remaining_table = etree.tostring(body[-1])

    result = normalize_cover(cover)

    assert result == {
        "cover_shapes_normalized": 2,
        "cover_spacer_paragraphs_removed": 3,
        "cover_title_paragraphs_promoted": 2,
    }

    assert xp(body[0], ".//w:t/text()") == ["Example case study"]

    assert xp(body[1], ".//w:t/text()") == ["Original description"]

    assert xp(
        body[0],
        "./w:pPr/w:outlineLvl/@w:val",
    ) == ["0"]

    assert xp(
        body[2],
        "./w:pPr/w:numPr/w:numId/@w:val",
    ) == ["10"]

    assert len(xp(body, ".//w:br[@w:type='page']")) == 1

    assert not xp(
        body,
        ".//wp:anchor | .//w:pict",
    )

    assert etree.tostring(body[-1]) == remaining_table


@pytest.mark.parametrize(
    "problem",
    [
        "fallback",
        "alt",
        "relationship",
        "extra",
        "unconverted",
    ],
)
def test_rejects_unsafe_cover(cover, problem):
    if problem == "fallback":
        xp(
            cover,
            ".//mc:Fallback//w:t",
        )[0].text = "Different title"

    elif problem == "alt":
        xp(
            cover,
            ".//wp:docPr",
        )[0].set(
            "descr",
            "Meaningful shape",
        )

    elif problem == "relationship":
        xp(
            cover,
            ".//wp:anchor",
        )[0].set(
            f"{{{NAMESPACES['r']}}}id",
            "rId99",
        )

    elif problem == "extra":
        body = cover.find(w_tag("body"))

        body[0].append(etree.Element(w_tag("bookmarkStart")))

    else:
        cover.find(w_tag("body")).insert(
            0,
            etree.Element(w_tag("tbl")),
        )

    before = etree.tostring(cover)

    with pytest.raises(
        ValueError,
        match="Unsupported SAP cover layout",
    ):
        normalize_cover(cover)

    assert etree.tostring(cover) == before


def test_rejects_second_normalization(cover):
    normalize_cover(cover)

    before = etree.tostring(cover)

    with pytest.raises(
        ValueError,
        match="Unsupported SAP cover layout",
    ):
        normalize_cover(cover)

    assert etree.tostring(cover) == before
