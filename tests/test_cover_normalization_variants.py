from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.cover_layout import (
    NAMESPACES,
    WPS,
    fingerprint,
    normalize_cover,
    raw_text,
    w_tag,
    xp,
)

from docx_table_converter.validator import (
    cover_wrappers,
    reading_sequence,
    elements,
)


def paragraph(value=None, style=None):
    p = etree.Element(w_tag("p"))

    if style is not None:
        props = etree.SubElement(
            p,
            w_tag("pPr"),
        )

        etree.SubElement(
            props,
            w_tag("pStyle"),
        ).set(w_tag("val"), style)

    if value is not None:
        run = etree.SubElement(
            p,
            w_tag("r"),
        )

        etree.SubElement(
            run,
            w_tag("t"),
        ).text = value

    return p


def rectangle(name, color, titles=()):
    # Synthetic modern and legacy compatibility branches.
    node = etree.fromstring(f'''
        <w:p xmlns:w="{NAMESPACES['w']}"
            xmlns:mc="{NAMESPACES['mc']}"
            xmlns:wp="{NAMESPACES['wp']}"
            xmlns:a="{NAMESPACES['a']}"
            xmlns:v="{NAMESPACES['v']}"
            xmlns:wps="{WPS}">
          <w:r>
            <mc:AlternateContent>
              <mc:Choice Requires="wps">
                <w:drawing>
                  <wp:anchor>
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
                        </wps:wsp>
                      </a:graphicData>
                    </a:graphic>
                  </wp:anchor>
                </w:drawing>
              </mc:Choice>
              <mc:Fallback>
                <w:pict>
                  <v:rect id="{name}"
                    fillcolor="#{color.lower()}"/>
                </w:pict>
              </mc:Fallback>
            </mc:AlternateContent>
          </w:r>
        </w:p>
    ''')

    if titles:
        primary = xp(node, ".//wps:wsp")[0]

        legacy = xp(node, ".//v:rect")[0]

        box = etree.SubElement(
            primary,
            f"{{{WPS}}}txbx",
        )

        content = etree.SubElement(
            box,
            w_tag("txbxContent"),
        )

        content.extend(titles)

        fallback = etree.SubElement(
            legacy,
            f"{{{NAMESPACES['v']}}}textbox",
        )

        fallback.append(
            deepcopy(content)
        )

    return node


def document(variant="sd"):
    root = etree.Element(
        w_tag("document")
    )

    body = etree.SubElement(
        root,
        w_tag("body"),
    )

    if variant == "fi":
        body.append(
            paragraph(style="Heading1")
        )

    elif variant == "wm":
        p = paragraph()

        props = etree.SubElement(
            p,
            w_tag("pPr"),
        )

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

        body.append(p)

    titles = [
        paragraph(
            "Example title",
            "Heading1Cover",
        )
    ]

    if variant == "co":
        titles.append(
            paragraph(
                "Example subtitle",
                "Heading1Cover",
            )
        )

    description = paragraph(
        "Example description",
        None if variant == "wm" else "Text1Cover",
    )

    if variant == "wm":
        props = etree.Element(
            w_tag("pPr")
        )

        description.insert(0, props)

        etree.SubElement(
            props,
            w_tag("spacing"),
        ).set(
            w_tag("line"),
            "360",
        )

    titles.append(description)

    if variant == "fi":
        titles.append(
            paragraph(style="Text1Cover")
        )

    first, second = (
        ("Rectangle 7", "Rectangle 8")
        if variant == "co"
        else ("Rectangle 2", "Rectangle 3")
    )

    body.append(
        rectangle(
            first,
            "D8D8D8",
            titles,
        )
    )

    body.append(
        rectangle(
            second,
            "943634",
        )
    )

    for label in (
        "Product",
        "Level",
        "Focus",
        "Authors",
        "Version",
        "Last Update",
    ):
        for value, style, level in [
            (label, "Heading2Cover", "0"),
            ("Example value", "Text2Cover", "1"),
        ]:
            p = paragraph(value, style)

            props = etree.SubElement(
                p.find(w_tag("pPr")),
                w_tag("numPr"),
            )

            etree.SubElement(
                props,
                w_tag("ilvl"),
            ).set(w_tag("val"), level)

            etree.SubElement(
                props,
                w_tag("numId"),
            ).set(w_tag("val"), "1")

            body.append(p)

    for label in (
        "MOTIVATION",
        "PREREQUISITES",
        "NOTES",
    ):
        body.append(
            paragraph(
                label,
                "Heading2Cover",
            )
        )

        body.append(
            paragraph(
                "Example text",
                "Text2Cover",
            )
        )

    # An unrelated inline image must survive normalization.
    image = paragraph(style="Text2Cover")

    drawing = etree.SubElement(
        etree.SubElement(
            image,
            w_tag("r"),
        ),
        w_tag("drawing"),
    )

    inline = etree.SubElement(
        drawing,
        f"{{{NAMESPACES['wp']}}}inline",
    )

    etree.SubElement(
        inline,
        f"{{{NAMESPACES['wp']}}}docPr",
        id="2",
        name="Example image",
        descr="Existing description",
    )

    body.append(image)
    body.append(paragraph())

    if variant == "co":
        table = etree.SubElement(
            body,
            w_tag("tbl"),
        )

        cell = etree.SubElement(
            etree.SubElement(
                table,
                w_tag("tr"),
            ),
            w_tag("tc"),
        )

        cell.append(
            paragraph(
                "Process Overview",
                "Heading1",
            )
        )

    else:
        p = paragraph()

        etree.SubElement(
            etree.SubElement(
                p,
                w_tag("r"),
            ),
            w_tag("br"),
        ).set(
            w_tag("type"),
            "page",
        )

        body.append(p)

        body.append(
            paragraph(
                "Process Overview",
                "Heading1",
            )
        )

    return root


@pytest.mark.parametrize(
    "variant",
    ["sd", "co", "fi", "wm"],
)
def test_normalize_variant(variant):
    root = document(variant)

    before = deepcopy(root).find(
        w_tag("body")
    )

    wrappers = cover_wrappers(before)

    assert len(wrappers) == 2

    body = root.find(w_tag("body"))

    last = fingerprint(body[-1])

    report = normalize_cover(root)

    count = 3 if variant == "co" else 2

    assert (
        report["cover_title_paragraphs_promoted"]
        == count
    )

    assert report["cover_shapes_normalized"] == 2

    assert raw_text(body[0]) == "Example title"

    assert (
        raw_text(body[count - 1])
        == "Example description"
    )

    assert fingerprint(body[-1]) == last

    assert (
        reading_sequence(before, wrappers)
        == reading_sequence(body, ())
    )

    assert (
        elements(before, ".//wp:inline", wrappers)
        == elements(body, ".//wp:inline")
    )

    assert not cover_wrappers(body)


def test_already_linear_overview():
    root = document("co")

    body = root.find(w_tag("body"))

    table = body[-1]

    heading = next(
        table.iter(w_tag("p"))
    )

    body.replace(table, heading)

    assert (
        normalize_cover(root)[
            "cover_title_paragraphs_promoted"
        ] == 3
    )

    assert body[-1] is heading


@pytest.mark.parametrize(
    "mutation",
    [
        "fallback",
        "alt",
        "pair",
        "field",
        "boundary",
    ],
)
def test_reject_without_mutating(mutation):
    root = document("co")

    body = root.find(w_tag("body"))

    if mutation == "fallback":
        xp(
            body,
            ".//mc:Fallback//w:t",
        )[0].text = "Different"

    elif mutation == "alt":
        xp(
            body,
            ".//wp:anchor/wp:docPr",
        )[0].set(
            "descr",
            "Meaningful image",
        )

    elif mutation == "pair":
        xp(
            body,
            ".//wp:anchor/wp:docPr",
        )[1].set(
            "name",
            "Rectangle 3",
        )

    elif mutation == "field":
        p = paragraph()

        etree.SubElement(
            p,
            w_tag("fldSimple"),
        )

        body.insert(0, p)

    elif mutation == "boundary":
        xp(
            body,
            ".//w:tbl//w:t",
        )[0].text = "Unrelated table"

    before = fingerprint(root)

    with pytest.raises(ValueError):
        normalize_cover(root)

    assert fingerprint(root) == before


def test_validator_rejects_unsafe_pair():
    root = document("co")

    body = root.find(w_tag("body"))

    xp(
        body,
        ".//wp:anchor/wp:docPr",
    )[0].set(
        "descr",
        "Meaningful",
    )

    with pytest.raises(ValueError):
        cover_wrappers(body)


def test_validator_detects_retained_image_change():
    root = document("fi")

    before = deepcopy(root).find(
        w_tag("body")
    )

    wrappers = cover_wrappers(before)

    normalize_cover(root)

    body = root.find(w_tag("body"))

    xp(
        body,
        ".//wp:inline/wp:docPr",
    )[0].set(
        "descr",
        "Changed",
    )

    assert (
        reading_sequence(before, wrappers)
        != reading_sequence(body, ())
    )
