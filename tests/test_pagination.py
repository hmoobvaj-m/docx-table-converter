import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.pagination import (
    MC,
    WPS,
    normalize_pagination,
    xp,
)


@pytest.fixture
def document():
    namespaces = " ".join(
        f'xmlns:{k}="{v}"'
        for k, v in {
            **NS,
            "mc": MC,
        }.items()
    )

    return etree.fromstring(
        f"""
        <w:document {namespaces}>
            <w:body>
                <w:p>
                    <w:r>
                        <w:t>Previous section</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:r>
                        <w:br w:type="page"/>
                    </w:r>
                </w:p>

                <w:p/>

                <w:p>
                    <w:pPr>
                        <w:spacing w:before="0"/>
                        <w:jc w:val="right"/>
                    </w:pPr>

                    <w:r>
                        <w:lastRenderedPageBreak/>
                        <w:br w:type="page"/>
                    </w:r>

                    <w:r>
                        <w:br w:type="page"/>
                    </w:r>

                    <w:r>
                        <mc:AlternateContent>
                            <mc:Choice Requires="a">
                                <w:drawing>
                                    <wp:inline>
                                        <a:graphic>
                                            <a:graphicData uri="{WPS}">
                                                <a:prstGeom prst="rect"/>
                                            </a:graphicData>
                                        </a:graphic>
                                    </wp:inline>
                                </w:drawing>
                            </mc:Choice>

                            <mc:Fallback>
                                <w:pict>
                                    <v:rect fillcolor="#943634"/>
                                </w:pict>
                            </mc:Fallback>
                        </mc:AlternateContent>
                    </w:r>
                </w:p>

                <w:p/>

                <w:p>
                    <w:pPr>
                        <w:pStyle w:val="Heading1"/>
                    </w:pPr>
                    <w:r>
                        <w:t>Step 1: Example</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:r>
                        <w:t>Instruction</w:t>
                        <w:br w:type="page"/>
                        <w:t>More</w:t>
                    </w:r>
                </w:p>

                <w:sectPr/>
            </w:body>
        </w:document>
        """,
        parser=etree.XMLParser(remove_blank_text=True),
    )


def test_normalize(document):
    expression = "//mc:AlternateContent | " "//w:t | //w:sectPr"

    before = [etree.tostring(n) for n in xp(document, expression)]

    result = normalize_pagination(document)

    assert result == {
        "pagination_boundaries_normalized": 1,
        "pagination_hard_breaks_removed": 3,
        "pagination_spacers_removed": 3,
        "pagination_hard_breaks_remaining": 1,
    }

    assert before == [etree.tostring(n) for n in xp(document, expression)]

    marker = xp(
        document,
        "//w:p[w:r/mc:AlternateContent]",
    )[0]

    assert [etree.QName(c).localname for c in marker.find(w_tag("pPr"))] == [
        "keepNext",
        "pageBreakBefore",
        "spacing",
        "jc",
    ]


def test_idempotent(document):
    normalize_pagination(document)

    before = etree.tostring(document)

    assert normalize_pagination(document)["pagination_boundaries_normalized"] == 0

    assert etree.tostring(document) == before


@pytest.mark.parametrize(
    "problem",
    [
        "heading",
        "graphic",
        "mixed_run",
        "bookmark",
        "section_property",
    ],
)
def test_unsupported_boundary_unchanged(document, problem):
    body = document.find(w_tag("body"))

    if problem == "heading":
        xp(body[5], ".//w:t")[0].text = "Unrelated heading"

    elif problem == "graphic":
        xp(body[3], ".//v:rect")[0].set("fillcolor", "#FFFFFF")

    elif problem == "mixed_run":
        etree.SubElement(
            body[3][1],
            w_tag("t"),
        ).text = "Keep me"

    elif problem == "bookmark":
        etree.SubElement(
            body[4],
            w_tag("bookmarkStart"),
        )

    else:
        etree.SubElement(
            body[3][0],
            w_tag("sectPr"),
        )

    before = etree.tostring(document)

    assert normalize_pagination(document)["pagination_boundaries_normalized"] == 0

    assert etree.tostring(document) == before


def test_reject_table(document):
    etree.SubElement(
        document.find(w_tag("body")),
        w_tag("tbl"),
    )

    before = etree.tostring(document)

    with pytest.raises(ValueError, match="table-free"):
        normalize_pagination(document)

    assert etree.tostring(document) == before


def test_trailing_spacers_without_standalone_break(document):
    body = document.find(w_tag("body"))

    body.remove(body[1])

    body.insert(
        1,
        etree.Element(w_tag("p")),
    )

    result = normalize_pagination(document)

    assert result["pagination_hard_breaks_removed"] == 2

    assert result["pagination_spacers_removed"] == 3
