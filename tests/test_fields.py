import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.fields import (
    ORIGINAL,
    TARGET,
    configure_toc,
    xp,
)


@pytest.fixture
def document():
    return etree.fromstring(rf"""
        <w:document xmlns:w="{NS['w']}">
            <w:body>
                <w:p>
                    <w:pPr>
                        <w:pStyle w:val="Heading1"/>
                    </w:pPr>
                    <w:r>
                        <w:t>Case study</w:t>
                    </w:r>
                </w:p>

                <w:p>
                    <w:r>
                        <w:fldChar w:fldCharType="begin"/>
                    </w:r>
                    <w:r>
                        <w:instrText xml:space="preserve"> {ORIGINAL} </w:instrText>
                    </w:r>
                    <w:r>
                        <w:fldChar w:fldCharType="separate"/>
                    </w:r>

                    <w:hyperlink w:anchor="Overview">
                        <w:r>
                            <w:t>Process Overview</w:t>
                        </w:r>
                        <w:r>
                            <w:fldChar w:fldCharType="begin"/>
                        </w:r>
                        <w:r>
                            <w:instrText> PAGEREF Overview \h </w:instrText>
                        </w:r>
                        <w:r>
                            <w:fldChar w:fldCharType="separate"/>
                        </w:r>
                        <w:r>
                            <w:t>2</w:t>
                        </w:r>
                        <w:r>
                            <w:fldChar w:fldCharType="end"/>
                        </w:r>
                    </w:hyperlink>
                </w:p>

                <w:p>
                    <w:r>
                        <w:fldChar w:fldCharType="end"/>
                    </w:r>
                </w:p>

                <w:p>
                    <w:pPr>
                        <w:pStyle w:val="Heading2"/>
                    </w:pPr>
                    <w:bookmarkStart
                        w:id="1"
                        w:name="Overview"/>
                    <w:r>
                        <w:t>Process Overview</w:t>
                    </w:r>
                    <w:bookmarkEnd w:id="1"/>
                </w:p>

                <w:p>
                    <w:fldSimple w:instr="DATE">
                        <w:r>
                            <w:t>Example</w:t>
                        </w:r>
                    </w:fldSimple>
                </w:p>
            </w:body>
        </w:document>
    """)


def test_configure(document):
    before = etree.tostring(document)

    assert configure_toc(document) == {
        "toc_fields_reconfigured": 1,
        "toc_entries_verified": 1,
        "toc_refresh_required": True,
    }

    instr = xp(document, "//w:instrText")[0]
    begin = xp(document, "//w:fldChar")[0]

    assert instr.text.strip() == TARGET
    assert begin.get(w_tag("dirty")) == "true"

    # Reverse the two authorized modifications.
    instr.text = f" {ORIGINAL} "

    del begin.attrib[w_tag("dirty")]

    # Everything else must remain identical.
    assert etree.tostring(document) == before


def test_idempotent(document):
    configure_toc(document)

    before = etree.tostring(document)

    assert configure_toc(document)["toc_fields_reconfigured"] == 0

    assert etree.tostring(document) == before


@pytest.mark.parametrize(
    "problem",
    [
        "locked",
        "anchor",
        "unclosed",
        "hierarchy",
        "switch",
        "simple",
    ],
)
def test_reject_unsafe_toc(document, problem):
    if problem == "locked":
        xp(document, "//w:fldChar")[0].set(w_tag("fldLock"), "1")

    elif problem == "anchor":
        xp(document, "//w:hyperlink")[0].set(w_tag("anchor"), "Missing")

    elif problem == "unclosed":
        node = xp(document, "//w:fldChar")[-1]
        node.getparent().remove(node)

    elif problem == "hierarchy":
        xp(
            document,
            "//w:pStyle[@w:val='Heading2']",
        )[
            0
        ].set(w_tag("val"), "Heading1")

    elif problem == "switch":
        xp(document, "//w:instrText")[0].text = r'TOC \o "1-3" \b Custom'

    else:
        xp(document, "//w:fldSimple")[0].set(w_tag("instr"), "TOC")

    before = etree.tostring(document)

    with pytest.raises(ValueError):
        configure_toc(document)

    assert etree.tostring(document) == before
