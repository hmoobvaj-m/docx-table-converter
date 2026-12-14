from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import NS, w_tag
from docx_table_converter.cover_picture import (
    A,
    PIC,
    DECOR,
    EXT,
    WP14,
    wp,
    xp,
    plan_cover_picture,
    apply_cover_picture,
)
from docx_table_converter.sap_cover import plan_cover
from docx_table_converter.validator import (
    expected_cover_pictures,
    reading_sequence,
    elements,
    sig,
)

from test_sap_cover_variants import cover, paragraph


def floating_cover():
    table, cells = cover()

    date = cells[0].findall(w_tag("p"))[-1]

    date.find(
        f"{w_tag('pPr')}/{w_tag('pStyle')}"
    ).set(
        w_tag("val"),
        "Heading2Cover",
    )

    date.find(
        f"{w_tag('r')}/{w_tag('t')}"
    ).text = "Jan. 2026"

    paragraph(cells[0])

    p = paragraph(
        cells[0],
        style=None,
    )

    run = etree.SubElement(
        p,
        w_tag("r"),
    )

    etree.SubElement(
        run,
        w_tag("rPr"),
    )

    drawing = etree.SubElement(
        run,
        w_tag("drawing"),
    )

    drawing.append(
        etree.fromstring(f'''
        <wp:anchor xmlns:wp="{NS['wp']}"
            xmlns:a="{A}"
            xmlns:pic="{PIC}"
            xmlns:r="{NS['r']}"
            xmlns:adec="{DECOR}"
            xmlns:wp14="{WP14}"
            behindDoc="0"
            locked="0"
            distL="100"
            wp14:anchorId="00000001"
            wp14:editId="00000002">

          <wp:simplePos x="0" y="0"/>

          <wp:positionH relativeFrom="column">
            <wp:posOffset>0</wp:posOffset>
          </wp:positionH>

          <wp:positionV relativeFrom="paragraph">
            <wp:posOffset>0</wp:posOffset>
          </wp:positionV>

          <wp:extent cx="1000" cy="2000"/>
          <wp:effectExtent l="0" t="0" r="0" b="0"/>
          <wp:wrapNone/>

          <wp:docPr id="1" name="Example picture">
            <a:extLst>
              <a:ext uri="{EXT}">
                <adec:decorative val="1"/>
              </a:ext>
            </a:extLst>
          </wp:docPr>

          <wp:cNvGraphicFramePr/>

          <a:graphic>
            <a:graphicData uri="{PIC}">
              <pic:pic>
                <pic:nvPicPr>
                  <pic:cNvPr id="1" name="Example picture">
                    <a:extLst>
                      <a:ext uri="{EXT}">
                        <adec:decorative val="1"/>
                      </a:ext>
                    </a:extLst>
                  </pic:cNvPr>
                  <pic:cNvPicPr/>
                </pic:nvPicPr>

                <pic:blipFill>
                  <a:blip r:embed="rIdExample"/>
                </pic:blipFill>

                <pic:spPr/>
              </pic:pic>
            </a:graphicData>
          </a:graphic>

        </wp:anchor>
        ''')
    )

    body = etree.Element(
        w_tag("body")
    )

    body.append(table)

    return body, table


def test_picture_plan_and_metadata():
    body, table = floating_cover()

    before = sig(table)

    assert (
        classify_table(table)["kind"]
        == "SAP_COVER_PAGE"
    )

    picture = plan_cover_picture(table)

    assert picture is not None

    plan = plan_cover(table)

    assert sig(table) == before

    assert (picture.date, 1) in plan
    assert (picture.paragraph, None) in plan

    assert sum(
        level == 0
        for _, level in plan
    ) == 6

    assert sum(
        level == 1
        for _, level in plan
    ) == 6

    assert picture.inline.get(
        f"{{{WP14}}}anchorId"
    ) == "00000001"

    assert picture.inline.get(
        f"{{{WP14}}}editId"
    ) is None

    for tag in (
        "extent",
        "effectExtent",
        "docPr",
        "cNvGraphicFramePr",
    ):
        assert sig(
            picture.anchor.find(wp(tag))
        ) == sig(
            picture.inline.find(wp(tag))
        )

    assert sig(
        picture.anchor[-1]
    ) == sig(
        picture.inline[-1]
    )


def test_expected_picture_and_sequence():
    body, table = floating_cover()

    before = deepcopy(body)

    expected = expected_cover_pictures(before)

    picture = plan_cover_picture(table)

    apply_cover_picture(picture)

    assert (
        reading_sequence(before, (), expected)
        == reading_sequence(body, ())
    )

    assert (
        reading_sequence(before, ())
        != reading_sequence(body, ())
    )

    assert xp(
        picture.date,
        "./w:pPr/w:pStyle/@w:val",
    ) == ["Text2Cover"]

    assert not xp(
        body,
        ".//wp:anchor",
    )


@pytest.mark.parametrize(
    "mutation",
    [
        "decorative",
        "description",
        "external",
        "shape",
        "locked",
        "position",
        "date",
        "extra_anchor",
    ],
)
def test_unsupported_picture_rejected(mutation):
    body, table = floating_cover()

    picture = plan_cover_picture(table)

    anchor = picture.anchor

    if mutation == "decorative":
        xp(
            anchor,
            ".//adec:decorative",
        )[0].set("val", "0")

    elif mutation == "description":
        anchor.find(wp("docPr")).set(
            "descr",
            "Meaningful",
        )

    elif mutation == "external":
        xp(
            anchor,
            ".//a:blip",
        )[0].set(
            f"{{{NS['r']}}}link",
            "external",
        )

    elif mutation == "shape":
        xp(
            anchor,
            ".//a:graphicData",
        )[0].set(
            "uri",
            "unsupported",
        )

    elif mutation == "locked":
        anchor.set("locked", "1")

    elif mutation == "position":
        etree.SubElement(
            anchor.find(wp("positionH")),
            w_tag("t"),
        ).text = "Do not discard"

    elif mutation == "date":
        picture.date.find(
            f"{w_tag('r')}/{w_tag('t')}"
        ).text = "Unknown category"

    elif mutation == "extra_anchor":
        anchor.getparent().append(
            deepcopy(anchor)
        )

    before = sig(table)

    assert plan_cover_picture(table) is None

    assert (
        classify_table(table)["kind"]
        == "COMPLEX"
    )

    with pytest.raises(ValueError):
        plan_cover(table)

    assert sig(table) == before


@pytest.mark.parametrize(
    "mutation",
    [
        "relationship",
        "dimensions",
        "decoration",
        "identity",
    ],
)
def test_validator_detects_picture_change(mutation):
    body, table = floating_cover()

    before = deepcopy(body)

    expected = expected_cover_pictures(before)

    picture = plan_cover_picture(table)

    apply_cover_picture(picture)

    inline = picture.inline

    if mutation == "relationship":
        xp(
            inline,
            ".//a:blip",
        )[0].set(
            f"{{{NS['r']}}}embed",
            "different",
        )

    elif mutation == "dimensions":
        inline.find(wp("extent")).set(
            "cx",
            "9999",
        )

    elif mutation == "decoration":
        xp(
            inline,
            ".//adec:decorative",
        )[0].set("val", "0")

    elif mutation == "identity":
        inline.find(wp("docPr")).set(
            "id",
            "2",
        )

    assert (
        reading_sequence(before, (), expected)
        != reading_sequence(body, ())
    )

    expression = ".//wp:inline | .//wp:anchor"

    assert (
        elements(before, expression, (), expected)
        != elements(body, expression)
    )
