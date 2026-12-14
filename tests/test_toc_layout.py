"""Synthetic TOC wrappers; no proprietary document content."""

from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import w_tag
from docx_table_converter.toc_layout import OLD_TOC, plan_toc_wrapper


def sub(parent, name, **attrs):
    return etree.SubElement(parent, w_tag(name), {w_tag(k): v for k, v in attrs.items()})


def paragraph(parent, style=None):
    p = sub(parent, 'p')
    if style:
        sub(sub(p, 'pPr'), 'pStyle', val=style)
    return p


def run(parent, name, value=None, **attrs):
    node = sub(sub(parent, 'r'), name, **attrs)
    node.text = value
    return node


def wrapper(trailing=True, end_properties=True):
    body = etree.Element(w_tag('body'))
    table = sub(body, 'tbl')
    sub(sub(table, 'tblPr'), 'tblpPr', horzAnchor='margin', tblpY='1')
    sub(sub(table, 'tblGrid'), 'gridCol', w='9600')
    row = sub(table, 'tr')
    sub(sub(row, 'trPr'), 'tblHeader')
    cell = sub(row, 'tc')
    sub(sub(cell, 'tcPr'), 'tcW', w='9600', type='dxa')
    control = sub(cell, 'sdt')
    props = sub(control, 'sdtPr')
    sub(props, 'id', val='123')
    part = sub(props, 'docPartObj')
    sub(part, 'docPartGallery', val='Table of Contents')
    sub(part, 'docPartUnique')
    if end_properties:
        sub(sub(control, 'sdtEndPr'), 'rPr')
    content = sub(control, 'sdtContent')
    run(paragraph(content, 'TOCHeading'), 't', 'Table of Contents')
    p = paragraph(content, 'TOC1')
    run(p, 'fldChar', fldCharType='begin')
    run(p, 'instrText', OLD_TOC)
    run(p, 'fldChar', fldCharType='separate')
    link = sub(p, 'hyperlink', anchor='_Toc123')
    run(link, 't', 'Process Overview')
    run(link, 'tab')
    run(link, 'fldChar', fldCharType='begin')
    run(link, 'instrText', r' PAGEREF _Toc123 \h ')
    run(link, 'fldChar', fldCharType='separate')
    run(link, 't', '2')
    run(link, 'fldChar', fldCharType='end')
    run(paragraph(content), 'fldChar', fldCharType='end')
    if trailing:
        paragraph(cell, 'Margin')
    return body, table, control


@pytest.mark.parametrize('trailing,end_properties', [(True, True), (True, False), (False, True)])
def test_toc_wrapper(trailing, end_properties):
    body, table, control = wrapper(trailing, end_properties)
    before = etree.tostring(body)
    assert classify_table(table)['kind'] == 'SAP_TOC_LAYOUT'
    plan = plan_toc_wrapper(table)
    assert etree.tostring(body) == before
    assert len(plan) == 1 + trailing
    expected = [etree.tostring(n) for n, _ in plan]
    for node, level in plan:
        assert level is None
        body.insert(body.index(table), node)
    body.remove(table)
    assert body[0] is control
    assert [etree.tostring(n) for n in body] == expected
    assert not list(body.iter(w_tag('tbl')))


@pytest.mark.parametrize('mutation', [
    'nested', 'second_row', 'second_cell', 'wide_grid', 'merged', 'caption',
    'other_control', 'locked_control', 'wrong_title', 'wrong_field',
    'unclosed_field', 'nested_wrong_field', 'extra_content', 'trailing_text',
    'trailing_break', 'drawing', 'revision', 'wrapper_text',
])
def test_reject_unsafe_toc_wrapper(mutation):
    body, table, control = wrapper()
    row = table.find(w_tag('tr'))
    cell = row.find(w_tag('tc'))
    props = control.find(w_tag('sdtPr'))
    content = control.find(w_tag('sdtContent'))
    if mutation == 'nested':
        other = sub(body, 'sdt')
        sub(other, 'sdtContent').append(table)
    elif mutation == 'second_row':
        table.append(deepcopy(row))
    elif mutation == 'second_cell':
        row.append(deepcopy(cell))
    elif mutation == 'wide_grid':
        sub(table.find(w_tag('tblGrid')), 'gridCol')
    elif mutation == 'merged':
        sub(cell.find(w_tag('tcPr')), 'vMerge')
    elif mutation == 'caption':
        sub(table.find(w_tag('tblPr')), 'tblCaption', val='Meaningful label')
    elif mutation == 'other_control':
        props.find(f"{w_tag('docPartObj')}/{w_tag('docPartGallery')}").set(w_tag('val'), 'Other')
    elif mutation == 'locked_control':
        sub(props, 'lock', val='sdtLocked')
    elif mutation == 'wrong_title':
        next(content.iter(w_tag('t'))).text = 'Other content'
    elif mutation == 'wrong_field':
        next(content.iter(w_tag('instrText'))).text = ' REF Example '
    elif mutation == 'unclosed_field':
        content.remove(content[-1])
    elif mutation == 'nested_wrong_field':
        list(content.iter(w_tag('instrText')))[1].text = ' REF Example '
    elif mutation == 'extra_content':
        cell.insert(1, paragraph(etree.Element('temporary')))
    elif mutation == 'trailing_text':
        run(cell[-1], 't', 'Meaningful content')
    elif mutation == 'trailing_break':
        run(cell[-1], 'br', type='page')
    elif mutation == 'drawing':
        run(content[0], 'drawing')
    elif mutation == 'revision':
        sub(content[0], 'ins')
    elif mutation == 'wrapper_text':
        row.text = 'Unexpected content'
    before = etree.tostring(body)
    assert classify_table(table)['kind'] != 'SAP_TOC_LAYOUT'
    with pytest.raises(ValueError, match='Unsupported SAP TOC wrapper'):
        plan_toc_wrapper(table)
    assert etree.tostring(body) == before
