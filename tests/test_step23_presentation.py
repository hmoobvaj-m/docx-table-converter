from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.constants import NS, w_tag
from docx_table_converter.fields import ORIGINAL
from docx_table_converter.presentation import (
    break_run, empty_spacer, format_heading, group_lists, marker,
    normalize_boundary, place_toc, project_toc_heading, xp,
)


def xml(content):
    return etree.fromstring(f'<root xmlns:w="{NS["w"]}" xmlns:wp="{NS["wp"]}" xmlns:a="{NS["a"]}" xmlns:v="{NS["v"]}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">{content}</root>')


def p(text, num=None, level=0):
    numbering = (f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr>' if num else '')
    return f'<w:p><w:pPr>{numbering}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>'


@pytest.mark.parametrize('content,expected', [
    ('<w:p/>', True),
    ('<w:p><w:pPr><w:rPr><w:lang w:val="en-US"/></w:rPr></w:pPr></w:p>', True),
    ('<w:p><w:bookmarkStart w:id="1" w:name="anchor"/></w:p>', False),
    ('<w:p><w:pPr><w:numPr/></w:pPr></w:p>', False),
    ('<w:p><w:r><w:t>Keep</w:t></w:r></w:p>', False),
    ('<w:p><w:pPr><w:sectPr/></w:pPr></w:p>', False),
])
def test_spacer_recognition(content, expected):
    assert empty_spacer(xml(content)[0]) is expected


@pytest.mark.parametrize('extra,expected', [('<w:rPr><w:lang w:val="en-US"/></w:rPr>', True), ('<w:instrText>PAGE</w:instrText>', False), ('<w:t>Do not remove</w:t>', False)])
def test_break_run_preserves_content(extra, expected):
    run = xml(f'<w:r>{extra}<w:br w:type="page"/></w:r>')[0]
    assert break_run(run) is expected


def red_marker():
    return '''<w:p><w:pPr><w:rPr><w:lang w:val="en-US"/></w:rPr></w:pPr><w:r><w:br w:type="page"/></w:r><w:r><w:br w:type="page"/></w:r><w:r><mc:AlternateContent><mc:Choice><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><a:prstGeom prst="rect"/></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect fillcolor="#943634"/></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>'''


def test_boundary_keeps_graphic_and_content():
    b = xml(p('previous') + '<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p/>' + red_marker() + '<w:p/>' + p('Heading'))
    h = b[-1]; graphic = b[3][-1]; original = etree.tostring(graphic)
    assert normalize_boundary(b, h) == (1, 3, 3)
    assert len(b) == 3
    assert etree.tostring(b[1][-1]) == original
    assert xp(b[1], './w:pPr/w:pageBreakBefore/@w:val') == ['1']
    assert xp(b[1], './w:pPr/w:keepNext/@w:val') == ['1']
    assert xp(b, './/w:t/text()') == ['previous', 'Heading']


def test_boundary_rejects_unrelated_graphic():
    b = xml(red_marker().replace('#943634','#000000') + p('Heading'))
    old = etree.tostring(b)
    assert marker(b[0]) is None
    assert normalize_boundary(b, b[-1]) == (0, 0, 0)
    assert etree.tostring(b) == old


def toc_markup(wrapped=True):
    heading = '<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr><w:r><w:t>Table of Contents</w:t></w:r></w:p>'
    field = f'<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>{ORIGINAL}</w:instrText><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Cached entry</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    return f'<w:sdt><w:sdtContent>{heading}{field}</w:sdtContent></w:sdt>' if wrapped else heading + field


@pytest.mark.parametrize('wrapped', [True,False])
def test_toc_uses_heading_not_empty_break_page(wrapped):
    b=xml(p('Overview')+'<w:p/><w:p><w:r><w:br w:type="page"/></w:r></w:p>'+toc_markup(wrapped))
    original=deepcopy(b)
    fields=[etree.tostring(n) for n in xp(b,'.//w:fldChar | .//w:instrText')]
    assert place_toc(b)==1
    assert not xp(b,'.//w:br[@w:type="page"]')
    assert xp(b,'.//w:p[w:pPr/w:pStyle[@w:val="TOCHeading"]]/w:pPr/w:pageBreakBefore/@w:val')==['1']
    assert fields==[etree.tostring(n) for n in xp(b,'.//w:fldChar | .//w:instrText')]
    assert xp(b,'.//w:t/text()')==xp(original,'.//w:t/text()')
    assert project_toc_heading(original)==1
    assert etree.tostring(xp(b,'.//w:p[w:pPr/w:pStyle[@w:val="TOCHeading"]]')[0]) == etree.tostring(xp(original,'.//w:p[w:pPr/w:pStyle[@w:val="TOCHeading"]]')[0])


def test_toc_does_not_authorize_arbitrary_heading():
    b=xml(toc_markup().replace('Table of Contents','Different title')); before=etree.tostring(b)
    assert place_toc(b)==0
    assert etree.tostring(b)==before


PROFILE={'fonts':{w_tag('ascii'):'Arial',w_tag('hAnsi'):'Arial'},'sizes':{'sz':'24','szCs':'24'}}


def test_short_record_groups_and_existing_list_membership():
    b=xml(p('First',8)+p('Value',8,1)+p('Second',8)+p('Other value',8,1)+p('Existing',3))
    original=etree.tostring(b[-1]); nums=[etree.tostring(q) for q in xp(b,'.//w:numPr')]
    assert group_lists(b,{'8'},PROFILE)==4
    assert xp(b,'./w:p/w:pPr/w:keepNext/@w:val')==['1','0','1','0']
    assert [etree.tostring(q) for q in xp(b,'.//w:numPr')]==nums
    assert etree.tostring(b[-1])==original
    assert xp(b,'./w:p/w:r/w:rPr/w:sz/@w:val')==['24']*4


def test_long_list_does_not_chain_to_next_page():
    b=xml(''.join(p(f'Item {i}',8) for i in range(9)))
    assert group_lists(b,{'8'},PROFILE)==9
    assert xp(b,'.//w:keepNext/@w:val')==['0']*9


def test_heading_keeps_bookmarks_and_text():
    b=xml('<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:bookmarkStart w:id="5" w:name="target"/><w:r><w:rPr><w:i/></w:rPr><w:t>Step 1</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>'); h=b[0]
    spacing=etree.Element(w_tag('spacing'),{w_tag('before'):'160',w_tag('after'):'80'})
    assert format_heading(h,PROFILE['fonts'],({'sz':'36','szCs':'32'},spacing))
    assert xp(h,'.//w:bookmarkStart/@w:name')==['target']
    assert xp(h,'.//w:t/text()')==['Step 1']
    assert xp(h,'.//w:rPr/w:i/@w:val')==['0']
    assert xp(h,'.//w:rPr/w:sz/@w:val')==['36']
