"""Regression coverage for the Step 23 pagination refinement."""
from copy import deepcopy
from lxml import etree
import pytest
from docx_table_converter.constants import w_tag
from docx_table_converter.presentation import (
    completion_marker, group_completion_markers, group_figure_captions,
    normalize_cover_dates, normalize_instructional_body, plain_text, xp,
)
from test_step23_corrective_presentation import xml, p, heading, number, square, PROFILE


def tag(value, uri="urn:schemas-microsoft-com:office:smarttags"):
    return f'<w:smartTag w:uri="{uri}" w:element="place">{value}</w:smartTag>'


def test_nested_smarttag_text_formats_without_removing_metadata():
    body = xml(heading("Step 1") + '<w:p>' + tag(tag('<w:r><w:rPr><w:b/></w:rPr><w:t>City</w:t></w:r>')) + '</w:p>')
    assert plain_text(body[1])
    old = [dict(q.attrib) for q in xp(body, './/w:smartTag')]
    assert normalize_instructional_body(body, body[0], PROFILE) == 1
    assert xp(body, './/w:rFonts/@w:ascii') == ['Arial']
    assert xp(body, './/w:t/text()') == ['Step 1', 'City']
    assert [dict(q.attrib) for q in xp(body, './/w:smartTag')] == old
    assert xp(body, './/w:b')


@pytest.mark.parametrize('value', [tag('<w:r><w:t>City</w:t></w:r>', 'urn:unknown'), tag('<w:ins><w:r><w:t>City</w:t></w:r></w:ins>')])
def test_unrecognized_smarttag_unchanged(value):
    b = xml(heading('Step 1') + '<w:p>' + value + '</w:p>')
    old = etree.tostring(b)
    assert not plain_text(b[1])
    assert normalize_instructional_body(b, b[0], PROFILE) == 0
    assert etree.tostring(b) == old


def anchor_markup(relative='paragraph', wrap='wrapNone'):
    return square().replace('<wp:inline>', f'<wp:anchor simplePos="0" behindDoc="0"><wp:positionH relativeFrom="column"><wp:posOffset>4400000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="{relative}"><wp:posOffset>80000</wp:posOffset></wp:positionV><wp:{wrap}/>').replace('</wp:inline>', '</wp:anchor>')


@pytest.mark.parametrize('markup', [square().replace('<w:p>', '<w:p><w:r><w:tab/></w:r><w:r><w:tab/></w:r>'), anchor_markup()])
def test_verified_marker_variants_preserve_payload(markup):
    b = xml(heading('Step 1') + p('Last instruction') + markup + heading('Step 2'))
    payload = etree.tostring(xp(b, './/w:drawing')[0])
    assert completion_marker(b[2])
    assert group_completion_markers(b, [b[0], b[-1]])['presentation_completion_markers_grouped'] == 1
    assert etree.tostring(xp(b, './/w:drawing')[0]) == payload
    assert xp(b[1], './w:pPr/w:keepNext/@w:val') == ['1']


@pytest.mark.parametrize('markup', [anchor_markup('page'), anchor_markup(wrap='wrapSquare'), anchor_markup().replace('80000','800000'), square().replace('<w:p>', '<w:p><w:r><w:tab/><w:t>data</w:t></w:r>')])
def test_marker_negative_variants(markup):
    b = xml(heading('Step 1') + p('Instruction') + markup + heading('Step 2'))
    old = etree.tostring(b)
    assert not completion_marker(b[2])
    group_completion_markers(b, [b[0], b[-1]])
    assert etree.tostring(b) == old


def test_tab_only_tail_removed_after_verified_marker():
    b = xml(heading('Step 1') + p('Instruction') + square() + '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="1380"/></w:tabs></w:pPr><w:r><w:tab/></w:r></w:p>' + heading('Step 2'))
    r = group_completion_markers(b, [b[0], b[-1]])
    assert r['presentation_completion_markers_grouped'] == 1
    assert r['presentation_completion_spacers_removed'] == 1
    assert len(b) == 4


def test_unverified_tab_tail_not_removed():
    b = xml(heading('Step 1') + p('Instruction') + '<w:p><w:r><w:tab/></w:r></w:p>' + heading('Step 2'))
    old = etree.tostring(b)
    group_completion_markers(b, [b[0], b[-1]])
    assert etree.tostring(b) == old


def test_short_list_value_remains_with_instruction_and_marker():
    b = xml(heading('Step 1') + p('Confirm the dialog') + p('Yes', number(0)) + square() + heading('Step 2'))
    nums = [etree.tostring(q) for q in xp(b, './/w:numPr')]
    assert group_completion_markers(b, [b[0], b[-1]])['presentation_closing_context_grouped'] == 1
    assert xp(b[1], './w:pPr/w:keepNext/@w:val') == ['1']
    assert xp(b[2], './w:pPr/w:keepNext/@w:val') == ['1']
    assert [etree.tostring(q) for q in xp(b, './/w:numPr')] == nums


def figure(height=1800000):
    return square(3000000, height).replace('wordprocessingShape', 'picture').replace('prst="rect"', 'prst="rect"')


def test_figure_caption_list_is_grouped_and_spacer_removed():
    b = xml(figure() + '<w:p/>' + p('Figure 2:', number(0)) + p('Enterprise Process Map', number(1)) + p('Next instruction'))
    old = etree.tostring(xp(b, './/w:drawing')[0])
    assert group_figure_captions(b) == (1, 1)
    assert xp(b[0], './w:pPr/w:keepNext/@w:val') == ['1']
    assert xp(b[1], './w:pPr/w:keepNext/@w:val') == ['1']
    assert etree.tostring(xp(b, './/w:drawing')[0]) == old
    assert not xp(b[-1], './w:pPr/w:keepNext')


def test_underlined_empty_paragraph_mark_between_figure_and_caption():
    spacer = '<w:p><w:pPr><w:pStyle w:val="Margin"/><w:rPr><w:u w:val="single"/><w:lang w:val="en-GB"/></w:rPr></w:pPr></w:p>'
    b = xml(figure() + spacer + p('Figure 2:') + p('Next instruction'))
    assert group_figure_captions(b) == (1, 1)
    assert xp(b[0], './w:pPr/w:keepNext/@w:val') == ['1']
    assert len(b) == 3


def test_large_figure_not_forced_into_caption_chain():
    b = xml(figure(5000000) + p('Figure 2:'))
    old = etree.tostring(b)
    assert group_figure_captions(b) == (0, 0)
    assert etree.tostring(b) == old


def test_cover_date_only_before_first_heading():
    b = xml(p('April 2026') + heading('Step 1') + p('April 2026'))
    assert normalize_cover_dates(b, b[1], PROFILE) == 1
    assert xp(b[0], './/w:rFonts/@w:ascii') == ['Arial']
    assert not xp(b[-1], './/w:rFonts')
