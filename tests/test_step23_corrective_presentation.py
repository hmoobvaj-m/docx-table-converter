"""Step 23 corrective regressions; synthetic XML, no private corpus required."""
from lxml import etree
import pytest

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.presentation import (
    completion_marker, group_completion_markers, group_lists, instructional_runs,
    normalize_instructional_body, plain_text, refine_cover_logo, xp,
)

PROFILE = {"fonts": {w_tag("ascii"): "Arial", w_tag("hAnsi"): "Arial"},
           "sizes": {"sz": "24", "szCs": "24"}}


def xml(content):
    ns = ' '.join(f'xmlns:{k}="{v}"' for k, v in NS.items() if k in {"w", "wp", "a", "v", "r"})
    return etree.fromstring(f'<root {ns}>{content}</root>')


def p(value, props=""):
    return f'<w:p><w:pPr>{props}</w:pPr><w:r><w:t>{value}</w:t></w:r></w:p>'


def heading(value):
    return p(value, '<w:pStyle w:val="Heading2"/>')


def number(level):
    return f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="8"/></w:numPr>'


def square(cx=120000, cy=120000):
    return f'<w:p><w:r><w:drawing><wp:inline><wp:extent cx="{cx}" cy="{cy}"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><a:prstGeom prst="rect"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'


@pytest.mark.parametrize("kind", ["spellStart", "spellEnd", "gramStart", "gramEnd"])
def test_proof_metadata_does_not_interrupt_record(kind):
    label = p("Component: TRHB1###", number(0)).replace("<w:r>", f'<w:proofErr w:type="{kind}"/><w:r>', 1)
    body = xml(label + p("Operation: 0030", number(1)) + p("Other record", number(0)) + p("Value", number(1)))
    saved = etree.tostring(xp(body, ".//w:proofErr")[0])
    assert plain_text(body[0])
    assert group_lists(body, {"8"}, PROFILE) == 4
    assert xp(body, ".//w:keepNext/@w:val") == ["1", "0", "1", "0"]
    assert etree.tostring(xp(body, ".//w:proofErr")[0]) == saved


def test_unknown_proof_metadata_not_authorized():
    assert not plain_text(xml('<w:p><w:proofErr w:type="unknown"/><w:r><w:t>text</w:t></w:r></w:p>')[0])


@pytest.mark.parametrize("marker_markup", [square(), p("Step 1 completed"), p("Schritt 1 abgeschlossen")])
def test_completion_marker_preserves_payload_and_groups(marker_markup):
    b = xml(heading("Step 1") + p("Last instruction") + '<w:p/><w:p><w:r><w:br w:type="page"/></w:r></w:p>' + marker_markup + heading("Step 2") + p("Next instruction"))
    payload = [etree.tostring(n) for n in xp(b, ".//w:drawing | .//w:t")]
    result = group_completion_markers(b, [b[0], b[-2]])
    assert result["presentation_completion_markers_grouped"] == 1
    assert result["presentation_completion_breaks_removed"] == 1
    assert result["presentation_completion_spacers_removed"] == 1
    assert xp(b[1], "./w:pPr/w:keepNext/@w:val") == ["1"]
    assert xp(b[2], "./w:pPr/w:keepNext/@w:val") == ["0"]
    assert [etree.tostring(n) for n in xp(b, ".//w:drawing | .//w:t")] == payload


@pytest.mark.parametrize("markup", [square(900000, 120000), square().replace('prst="rect"', 'prst="ellipse"'), square().replace('<a:prstGeom', '<a:prstGeom r:id="rId3"'), p("Unrelated text")])
def test_unknown_marker_not_modified(markup):
    b = xml(heading("Step 1") + p("Instruction") + markup + heading("Step 2"))
    saved = etree.tostring(b)
    assert not completion_marker(b[2])
    assert group_completion_markers(b, [b[0], b[-1]])["presentation_completion_markers_grouped"] == 0
    assert etree.tostring(b) == saved


def test_marker_in_middle_not_modified():
    b = xml(heading("Step 1") + p("Instruction") + square() + p("More text"))
    saved = etree.tostring(b)
    assert group_completion_markers(b, [b[0]])["presentation_completion_markers_grouped"] == 0
    assert etree.tostring(b) == saved


def test_body_font_normalization_preserves_emphasis_links_and_images():
    b = xml(heading("Step 1") + '<w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:asciiTheme="minorHAnsi"/><w:b/><w:i/><w:u w:val="single"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>Text</w:t></w:r><w:hyperlink r:id="rId5"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Link</w:t></w:r></w:hyperlink><w:r><w:drawing/></w:r></w:p>' + heading("Step 2"))
    drawing = etree.tostring(xp(b, ".//w:drawing")[0])
    assert normalize_instructional_body(b, b[0], PROFILE) == 1
    assert xp(b[1], ".//w:rFonts/@w:ascii") == ["Arial", "Arial"]
    assert not xp(b[1], ".//w:rFonts/@w:asciiTheme")
    assert xp(b[1], ".//w:sz/@w:val") == ["24", "24"]
    assert xp(b[1], ".//w:b | .//w:i | .//w:u | .//w:vertAlign")
    assert xp(b[1], ".//w:hyperlink/@r:id") == ["rId5"]
    assert etree.tostring(xp(b, ".//w:drawing")[0]) == drawing
    assert not xp(b[-1], ".//w:rFonts")


@pytest.mark.parametrize("content", [
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>Field</w:t></w:r>',
    '<w:ins w:id="1"><w:r><w:t>Revision</w:t></w:r></w:ins>',
    '<w:r><w:t>Mixed symbol</w:t><w:sym w:font="Wingdings" w:char="F0A7"/></w:r>',
])
def test_sensitive_run_or_container_is_not_reformatted(content):
    b = xml(heading("Step 1") + f'<w:p>{content}</w:p>')
    original = etree.tostring(b)
    assert not instructional_runs(b[1])
    assert normalize_instructional_body(b, b[0], PROFILE) == 0
    assert etree.tostring(b) == original


def test_cover_logo_refinement_is_in_flow_and_preserves_payload():
    b = xml(p("Notes content") + square())
    saved = etree.tostring(xp(b, ".//w:drawing")[0])
    refine_cover_logo(b[1], keep_previous=True)
    assert xp(b[1], "./w:pPr/w:jc/@w:val") == ["left"]
    assert xp(b[1], "./w:pPr/w:spacing/@w:before") == ["120"]
    assert xp(b[0], "./w:pPr/w:keepNext/@w:val") == ["1"]
    assert etree.tostring(xp(b, ".//w:drawing")[0]) == saved
    assert not xp(b, ".//wp:anchor")
