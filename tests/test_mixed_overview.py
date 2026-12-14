"""Synthetic mixed Process Overview/TOC fixtures."""

from copy import deepcopy

import pytest
from lxml import etree

from docx_table_converter.classifier import classify_table
from docx_table_converter.constants import w_tag
from docx_table_converter.converter import apply_list
from docx_table_converter.mixed_overview import (
    A, PIC, R, WP14, mixed_overview_plan, plan_mixed_overview, wp,
)
from docx_table_converter.sap_section import normalize_employees, raw_text
from test_overview_variants import paragraph, row, run, sub
from test_toc_layout import wrapper


def frame(p):
    f = sub(p.find(w_tag('pPr')), 'framePr')
    for k, v in {'hSpace': '0', 'wrap': 'auto', 'vAnchor': 'margin',
                 'hAnchor': 'text', 'yAlign': 'inline'}.items():
        f.set(w_tag(k), v)
    return f


def picture(p):
    drawing = sub(sub(p, 'r'), 'drawing')
    anchor = etree.SubElement(drawing, wp('anchor'), {
        'distT': '0', 'distB': '0', 'distL': '114300', 'distR': '114300',
        'simplePos': '0', 'relativeHeight': '10', 'behindDoc': '0', 'locked': '0',
        'layoutInCell': '1', 'allowOverlap': '1',
        f'{{{WP14}}}anchorId': 'ABCDEF01', f'{{{WP14}}}editId': 'ABCDEF02',
    })
    etree.SubElement(anchor, wp('simplePos'), x='0', y='0')
    for k, rel in [('positionH', 'column'), ('positionV', 'paragraph')]:
        etree.SubElement(etree.SubElement(anchor, wp(k), relativeFrom=rel), wp('posOffset')).text = '0'
    etree.SubElement(anchor, wp('extent'), cx='500', cy='300')
    etree.SubElement(anchor, wp('effectExtent'), l='0', t='0', r='0', b='0')
    etree.SubElement(anchor, wp('wrapNone'))
    etree.SubElement(anchor, wp('docPr'), id='12', name='Example', descr='Original diagram')
    etree.SubElement(anchor, wp('cNvGraphicFramePr'))
    graphic = etree.SubElement(anchor, f'{{{A}}}graphic')
    data = etree.SubElement(graphic, f'{{{A}}}graphicData', uri=PIC)
    pic = etree.SubElement(data, f'{{{PIC}}}pic')
    nv = etree.SubElement(pic, f'{{{PIC}}}nvPicPr')
    etree.SubElement(nv, f'{{{PIC}}}cNvPr', id='0', name='Example', descr='Original diagram')
    fill = etree.SubElement(pic, f'{{{PIC}}}blipFill')
    etree.SubElement(fill, f'{{{A}}}blip', {f'{{{R}}}embed': 'rId4'})
    return anchor


def mixed(mm):
    body = etree.Element(w_tag('body'))
    table = sub(body, 'tbl')
    width = 4 if mm else 3
    grid = sub(table, 'tblGrid')
    for _ in range(width):
        sub(grid, 'gridCol')
    marker, heading = row(table, (1, width-1))
    paragraph(marker)
    title = paragraph(heading, 'Process Overview', 'Heading1')
    main, time = row(table, (2, 1), width-3)
    paragraph(main, 'Learning Objective Example.')
    paragraph(main, 'Scenario Example.')
    first = paragraph(main, 'Employees involved')
    run(first, 'tab', 'Person 1 (Role 1)')
    second = paragraph(main)
    run(second, 'tab', 'Person 2 (Role 2)')
    if mm:
        for _ in range(3):
            run(second, 'tab')
        run(second, 'tab', 'Person 3 (Role 3)')
        for i in range(4, 10):
            run(paragraph(main), 'tab', f'Person {i} (Role {i})')
    paragraph(time, 'Time 30 min')
    for c in row(table, (2, 1) if mm else (3,), width-3):
        paragraph(c)
    content, = row(table, (3,), width-3)
    paragraph(content, 'Original narrative.')
    anchor = picture(paragraph(content)) if mm else None
    closing, = row(table, (3,), width-3)
    paragraph(closing)
    toc_cell, = row(table, (3,), width-3)
    _, _, control = wrapper(trailing=False)
    if not mm:
        frame(title)
        paragraph(toc_cell, style='Margin')
        c = control.find(w_tag('sdtContent'))
        blank = paragraph(c, style='TOCHeading')
        c.insert(0, blank)
        frame(blank)
        frame(c[1])
    toc_cell.append(control)
    paragraph(toc_cell, style='Margin')
    return body, table, control, anchor, second


def signature(n):
    return n.tag, tuple(sorted(n.attrib.items())), n.text, tuple(signature(c) for c in n)


@pytest.mark.parametrize('mm', [False, True])
def test_mixed_overview(mm):
    body, table, control, anchor, _ = mixed(mm)
    before = signature(body)
    control_before = signature(control)
    texts = [n.text for n in body.iter(w_tag('t'))]
    assert classify_table(table)['kind'] == 'SAP_MIXED_OVERVIEW_TOC_LAYOUT'
    plan = mixed_overview_plan(table)
    blocks = plan_mixed_overview(table)
    assert signature(body) == before
    assert [n for n, _ in blocks] == list(plan.blocks)
    for node, level in blocks:
        assert level is None
        body.insert(body.index(table), node)
    body.remove(table)
    if mm:
        expected = [signature(n) for n in list(anchor)[3:5] + list(anchor)[6:]]
        anchor.getparent().replace(anchor, plan.inline)
        assert [signature(n) for n in plan.inline] == expected
    levels = (etree.Element(w_tag('lvl')), etree.Element(w_tag('lvl')))
    count = normalize_employees(plan.group, None, levels, lambda *args: 7,
                                apply_list, tab_separated=plan.tab_separated)
    assert count == (9 if mm else 2)
    bullets = [p for p in body if p.find(f"{w_tag('pPr')}/{w_tag('numPr')}") is not None]
    assert [raw_text(p) for p in bullets] == [f'Person {i} (Role {i})' for i in range(1, count+1)]
    assert [n.text for n in body.iter(w_tag('t'))] == texts
    assert not list(body.iter(wp('anchor')))
    assert not list(body.iter(w_tag('tbl')))
    assert control.getparent() is body and signature(control) == control_before


@pytest.mark.parametrize('mm', [False, True])
@pytest.mark.parametrize('mutation', ['nested', 'wrong_grid', 'wrapper_caption', 'extra_control',
                                     'wrong_title', 'bad_field', 'revision', 'spacer_text'])
def test_mixed_rejects_common_mutations(mm, mutation):
    body, table, control, anchor, second = mixed(mm)
    rows = table.findall(w_tag('tr'))
    if mutation == 'nested':
        sub(rows[3].find(w_tag('tc')), 'tbl')
    elif mutation == 'wrong_grid':
        sub(table.find(w_tag('tblGrid')), 'gridCol')
    elif mutation == 'wrapper_caption':
        sub(sub(table, 'tblPr'), 'tblCaption', 'Meaningful label')
    elif mutation == 'extra_control':
        rows[4].find(w_tag('tc')).append(deepcopy(control))
    elif mutation == 'wrong_title':
        next(rows[0].iter(w_tag('t'))).text = 'Example Challenge'
    elif mutation == 'bad_field':
        next(control.iter(w_tag('instrText'))).text = 'REF Example'
    elif mutation == 'revision':
        sub(second, 'ins')
    elif mutation == 'spacer_text':
        run(rows[2].find(f"{w_tag('tc')}/{w_tag('p')}"), 'Meaningful text')
    before = signature(body)
    assert classify_table(table)['kind'] != 'SAP_MIXED_OVERVIEW_TOC_LAYOUT'
    with pytest.raises(ValueError):
        plan_mixed_overview(table)
    assert signature(body) == before


@pytest.mark.parametrize('mutation', ['locked', 'external', 'position', 'wrong_row',
                                     'bad_tabs', 'extra_employee'])
def test_mixed_rejects_mm_mutations(mutation):
    body, table, control, anchor, second = mixed(True)
    if mutation == 'locked':
        anchor.set('locked', '1')
    elif mutation == 'external':
        next(anchor.iter(f'{{{A}}}blip')).set(f'{{{R}}}link', 'rId6')
    elif mutation == 'position':
        anchor.find(wp('positionH')).set('relativeFrom', 'page')
    elif mutation == 'wrong_row':
        table.findall(w_tag('tr'))[4].find(w_tag('tc')).append(anchor.getparent().getparent().getparent())
    elif mutation == 'bad_tabs':
        second.remove(second.findall(w_tag('r'))[1])
    elif mutation == 'extra_employee':
        run(paragraph(second.getparent()), 'tab', 'Person 10 (Role 10)')
    assert mixed_overview_plan(table) is None


@pytest.mark.parametrize('mutation', ['frame_wrap', 'extra_frame', 'nonempty_leading_toc'])
def test_mixed_rejects_co_mutations(mutation):
    body, table, control, anchor, second = mixed(False)
    if mutation == 'frame_wrap':
        next(control.iter(w_tag('framePr'))).set(w_tag('wrap'), 'around')
    elif mutation == 'extra_frame':
        frame(second)
    elif mutation == 'nonempty_leading_toc':
        run(control.find(w_tag('sdtContent'))[0], 'Unexpected text')
    assert mixed_overview_plan(table) is None
