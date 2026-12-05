import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.list_normalization import (
    W14,
    normalize_multiline_lists,
    xp,
)


@pytest.fixture
def numbering():
    return etree.fromstring(f"""
        <w:numbering xmlns:w="{NS['w']}">
            <w:abstractNum w:abstractNumId="1">
                <w:multiLevelType w:val="singleLevel"/>
                <w:lvl w:ilvl="0">
                    <w:numFmt w:val="bullet"/>
                </w:lvl>
            </w:abstractNum>
            <w:num w:numId="10">
                <w:abstractNumId w:val="1"/>
            </w:num>
        </w:numbering>
    """)


def document(content):
    return etree.fromstring(f"""
        <w:document
            xmlns:w="{NS['w']}"
            xmlns:w14="{W14}">
            <w:body>
                <w:p
                    w14:paraId="12345678"
                    w14:textId="12345679">
                    <w:pPr>
                        <w:numPr>
                            <w:ilvl w:val="0"/>
                            <w:numId w:val="10"/>
                        </w:numPr>
                    </w:pPr>
                    {content}
                </w:p>
            </w:body>
        </w:document>
    """)


def test_split(numbering):
    root = document(
        "<w:r><w:rPr><w:b/></w:rPr>"
        "<w:t>USD</w:t><w:br/>"
        "<w:t>001</w:t></w:r>"
        "<w:r><w:br/><w:t>MI00</w:t></w:r>"
    )

    report = normalize_multiline_lists(
        root,
        numbering,
        {10},
    )

    assert report == {
        "multiline_paragraphs_split": 1,
        "multiline_items_added": 2,
        "multiline_paragraphs_skipped": 0,
    }

    paragraphs = xp(
        root,
        "./w:body/w:p",
    )

    assert [xp(p, ".//w:t/text()") for p in paragraphs] == [
        ["USD"],
        ["001"],
        ["MI00"],
    ]

    assert len(xp(root, ".//w:b")) == 2

    assert xp(root, ".//w:numId/@w:val") == ["10"] * 3

    assert paragraphs[0].get(f"{{{W14}}}paraId") == "12345678"

    assert all(p.get(f"{{{W14}}}paraId") is None for p in paragraphs[1:])

    before = etree.tostring(root)

    assert (
        normalize_multiline_lists(
            root,
            numbering,
            {10},
        )["multiline_items_added"]
        == 0
    )

    assert etree.tostring(root) == before


@pytest.mark.parametrize(
    "content",
    [
        ("<w:r><w:t>GUI 800</w:t>" "<w:br/></w:r>"),
        ("<w:r><w:t>Ordinary sentence</w:t>" "<w:br/><w:t>continued.</w:t></w:r>"),
        ("<w:r><w:t>USD</w:t>" '<w:br w:type="page"/>' "<w:t>001</w:t></w:r>"),
        ("<w:r><w:t>USD</w:t>" "<w:br/><w:br/>" "<w:t>001</w:t></w:r>"),
        (
            "<w:r><w:t>USD</w:t><w:br/>"
            '<w:sym w:font="Symbol" '
            'w:char="F0AE"/></w:r>'
        ),
    ],
)
def test_ambiguous_unchanged(
    numbering,
    content,
):
    root = document(content)

    before = etree.tostring(root)

    assert (
        normalize_multiline_lists(
            root,
            numbering,
            {10},
        )["multiline_paragraphs_skipped"]
        == 1
    )

    assert etree.tostring(root) == before


@pytest.mark.parametrize(
    "existing",
    [True, False],
)
def test_scope(numbering, existing):
    root = document("<w:r><w:t>USD</w:t><w:br/>" "<w:t>001</w:t></w:r>")

    if not existing:
        xp(
            numbering,
            ".//w:numFmt",
        )[0].set(
            w_tag("val"),
            "decimal",
        )

    before = etree.tostring(root)

    assert (
        normalize_multiline_lists(
            root,
            numbering,
            {99} if existing else {10},
        )["multiline_items_added"]
        == 0
    )

    assert etree.tostring(root) == before
