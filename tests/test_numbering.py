from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.numbering import import_list, reference_levels


@pytest.fixture
def reference():
    return etree.fromstring(f"""
        <w:numbering xmlns:w="{NS['w']}">
            <w:abstractNum w:abstractNumId="15">
                <w:lvl w:ilvl="0">
                    <w:start w:val="1"/>
                    <w:numFmt w:val="decimal"/>
                    <w:lvlText w:val="%1."/>
                    <w:lvlJc w:val="left"/>
                    <w:pPr>
                        <w:ind w:left="720" w:hanging="360"/>
                    </w:pPr>
                </w:lvl>
                <w:lvl w:ilvl="1">
                    <w:start w:val="1"/>
                    <w:numFmt w:val="bullet"/>
                    <w:lvlText w:val="&#xF0B7;"/>
                    <w:lvlJc w:val="left"/>
                    <w:pPr>
                        <w:ind w:left="1440" w:hanging="360"/>
                    </w:pPr>
                    <w:rPr>
                        <w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>
                    </w:rPr>
                </w:lvl>
            </w:abstractNum>
            <w:num w:numId="1">
                <w:abstractNumId w:val="15"/>
            </w:num>
        </w:numbering>
    """)


def test_reference_levels(reference):
    before = etree.tostring(reference)
    levels = reference_levels(reference)

    assert levels[0].find(w_tag("numFmt")).get(w_tag("val")) == "decimal"

    assert levels[1].find(w_tag("numFmt")).get(w_tag("val")) == "bullet"

    assert (
        levels[1].find(f"{w_tag('rPr')}/{w_tag('rFonts')}").get(w_tag("ascii"))
        == "Symbol"
    )

    assert etree.tostring(reference) == before
    assert levels[0].getparent() is None


def test_import_preserves_existing_definitions(reference):
    destination = deepcopy(reference)

    original = [etree.tostring(node) for node in destination]

    levels = reference_levels(reference)

    assert import_list(destination, levels) == 2

    assert etree.tostring(destination[0]) == original[0]
    assert etree.tostring(destination[2]) == original[1]

    new_abstract = destination[1]

    assert new_abstract.get(w_tag("abstractNumId")) == "16"

    assert [
        etree.tostring(node, method="c14n")
        for node in new_abstract.findall(w_tag("lvl"))
    ] == [etree.tostring(node, method="c14n") for node in levels]


def test_independent_numbering_instances(reference):
    destination = deepcopy(reference)
    levels = reference_levels(reference)

    assert import_list(destination, levels) == 2
    assert import_list(destination, levels) == 3

    assert destination.xpath(
        "./w:num/w:abstractNumId/@w:val",
        namespaces=NS,
    ) == ["15", "16", "17"]


def test_cleanup_order(reference):
    destination = deepcopy(reference)

    etree.SubElement(destination, w_tag("numIdMacAtCleanup")).set(w_tag("val"), "1")

    import_list(destination, reference_levels(reference))

    assert [etree.QName(node).localname for node in destination] == [
        "abstractNum",
        "abstractNum",
        "num",
        "num",
        "numIdMacAtCleanup",
    ]


def test_rejects_reference_override(reference):
    etree.SubElement(
        reference.find(w_tag("num")),
        w_tag("lvlOverride"),
    )

    with pytest.raises(ValueError, match="overrides"):
        reference_levels(reference)


def test_rejects_picture_dependency(reference):
    level = reference.find(f"{w_tag('abstractNum')}/{w_tag('lvl')}")

    etree.SubElement(level, w_tag("lvlPicBulletId"))

    with pytest.raises(ValueError, match="dependency"):
        reference_levels(reference)


def test_rejects_duplicate_destination_ids(reference):
    destination = deepcopy(reference)

    destination.append(deepcopy(destination.find(w_tag("num"))))

    before = etree.tostring(destination)

    with pytest.raises(ValueError, match="Duplicate"):
        import_list(destination, reference_levels(reference))

    assert etree.tostring(destination) == before
