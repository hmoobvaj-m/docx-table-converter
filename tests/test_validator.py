from base64 import b64decode
from io import BytesIO
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from docx_table_converter.constants import (
    DOCUMENT_PART,
    w_tag,
)

from docx_table_converter.validator import (
    NEW_TOC,
    OLD_TOC,
    STYLES,
    validate,
    xp,
)


PNG = b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCA"
    "AAAC0lEQVR42mP8/x8AAwMCAO+jR2kAAAAASUVORK5CYII="
)


def element(tag, **attrs):
    node = OxmlElement(f"w:{tag}")

    for key, value in attrs.items():
        node.set(qn(f"w:{key}"), value)

    return node


@pytest.fixture
def source(tmp_path):
    path = tmp_path / "source.docx"

    doc = Document()

    first = doc.add_paragraph("First value 001")

    first._p.insert(
        0,
        element(
            "bookmarkStart",
            id="42",
            name="Target",
        ),
    )

    first._p.append(
        element("bookmarkEnd", id="42")
    )

    second = doc.add_paragraph("Second value USD")

    link = element("hyperlink", anchor="Target")
    run = element("r")
    text = element("t")

    text.text = "Go to target"

    run.append(text)
    link.append(run)
    second._p.append(link)

    second.add_run()._r.append(
        element(
            "sym",
            font="Symbol",
            char="F0AE",
        )
    )

    picture = (
        doc.add_paragraph()
        .add_run()
        .add_picture(BytesIO(PNG))
    )

    picture._inline.docPr.set(
        "descr", "Sample image"
    )

    p = doc.add_paragraph("List value")

    num = (
        p._p.get_or_add_pPr()
        .get_or_add_numPr()
    )

    num.get_or_add_numId().val = 1
    num.get_or_add_ilvl().val = 0

    doc.save(path)

    return path


def rewrite(source, output, part, modify):
    with (
        ZipFile(source) as old,
        ZipFile(output, "w") as new,
    ):
        for info in old.infolist():
            data = old.read(info.filename)

            if info.filename == part:
                data = modify(data)

            new.writestr(info, data)


def xml_change(data, action):
    root = etree.fromstring(data)

    action(root)

    return etree.tostring(root)


def test_preservation(source, tmp_path):
    output = tmp_path / "copy.docx"

    original = source.read_bytes()

    output.write_bytes(original)

    result = validate(source, output)

    assert result["integrity_passed"]
    assert result["status"] == "REVIEW"
    assert result["alt_text"]["described"] == 1

    assert (
        source.read_bytes()
        == output.read_bytes()
        == original
    )


@pytest.mark.parametrize(
    "expression, attribute, value, expected",
    [
        (
            "//w:t",
            None,
            "Changed",
            "Text node sequence (whitespace-normalized)",
        ),
        (
            "//wp:docPr",
            "descr",
            "",
            "Drawings",
        ),
        (
            "//w:sym",
            w_tag("char"),
            "F0AF",
            "Symbols",
        ),
        (
            "//w:hyperlink",
            w_tag("anchor"),
            "Missing",
            "Bookmark references",
        ),
        (
            "//w:numPr/w:numId",
            w_tag("val"),
            "9999",
            "Native list references",
        ),
        (
            "//w:bookmarkEnd",
            w_tag("id"),
            "99",
            "Bookmark references",
        ),
    ],
)
def test_detect_mutation(
    source,
    tmp_path,
    expression,
    attribute,
    value,
    expected,
):
    output = tmp_path / "changed.docx"

    def action(root):
        node = xp(root, expression)[0]

        if attribute is None:
            node.text = value
        else:
            node.set(attribute, value)

    rewrite(
        source,
        output,
        DOCUMENT_PART,
        lambda d: xml_change(d, action),
    )

    report = validate(source, output)

    assert not report["integrity_passed"]

    assert any(
        c["name"] == expected
        and c["status"] == "FAIL"
        for c in report["checks"]
    )


def test_reordered_text(source, tmp_path):
    output = tmp_path / "reordered.docx"

    def action(root):
        body = root.find(w_tag("body"))
        body.insert(0, body[1])

    rewrite(
        source,
        output,
        DOCUMENT_PART,
        lambda d: xml_change(d, action),
    )

    assert not validate(
        source, output
    )["integrity_passed"]


def test_media_change(source, tmp_path):
    output = tmp_path / "changed_media.docx"

    with ZipFile(source) as archive:
        part = next(
            name
            for name in archive.namelist()
            if name.startswith("word/media/")
        )

    rewrite(
        source,
        output,
        part,
        lambda d: d + b"changed",
    )

    assert not validate(
        source, output
    )["integrity_passed"]


def test_existing_style_change(source, tmp_path):
    output = tmp_path / "changed_style.docx"

    def action(root):
        xp(
            root, "./w:style/w:name"
        )[0].set(w_tag("val"), "Changed")

    rewrite(
        source,
        output,
        STYLES,
        lambda d: xml_change(d, action),
    )

    assert not validate(
        source, output
    )["integrity_passed"]


def test_authorized_toc(tmp_path):
    source = tmp_path / "toc.docx"
    output = tmp_path / "updated.docx"

    doc = Document()

    doc.add_heading("Title", level=1)

    p = doc.add_paragraph()

    p.add_run()._r.append(
        element(
            "fldChar",
            fldCharType="begin",
        )
    )

    instr = element("instrText")
    instr.text = f" {OLD_TOC} "

    p.add_run()._r.append(instr)

    p.add_run()._r.append(
        element(
            "fldChar",
            fldCharType="separate",
        )
    )

    link = element("hyperlink", anchor="Step")
    run = element("r")
    t = element("t")

    t.text = "Process Overview"

    run.append(t)
    link.append(run)
    p._p.append(link)

    p.add_run()._r.append(
        element(
            "fldChar",
            fldCharType="end",
        )
    )

    heading = doc.add_heading(
        "Process Overview",
        level=2,
    )

    heading._p.insert(
        1,
        element(
            "bookmarkStart",
            id="42",
            name="Step",
        ),
    )

    heading._p.append(
        element("bookmarkEnd", id="42")
    )

    doc.save(source)

    def action(root):
        xp(
            root, "//w:instrText"
        )[0].text = f" {NEW_TOC} "

        xp(
            root, "//w:fldChar"
        )[0].set(w_tag("dirty"), "true")

    rewrite(
        source,
        output,
        DOCUMENT_PART,
        lambda d: xml_change(d, action),
    )

    assert not validate(
        source, output
    )["integrity_passed"]

    assert validate(
        source,
        output,
        sap_toc=True,
    )["integrity_passed"]


def test_moved_image(source, tmp_path):
    output = tmp_path / "moved_image.docx"

    def action(root):
        body = root.find(w_tag("body"))

        picture = xp(
            body, "./w:p[.//wp:inline]"
        )[0]

        body.insert(0, picture)

    rewrite(
        source,
        output,
        DOCUMENT_PART,
        lambda d: xml_change(d, action),
    )

    report = validate(source, output)

    assert any(
        c["name"] == "Text and object sequence"
        and c["status"] == "FAIL"
        for c in report["checks"]
    )
