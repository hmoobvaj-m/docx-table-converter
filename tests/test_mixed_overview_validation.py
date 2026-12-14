"""Verify mixed Overview pictures and TOC control integrity in DOCX packages."""

from copy import deepcopy
from zipfile import ZipFile

import pytest
from lxml import etree

from docx_table_converter.constants import DOCUMENT_PART, NUMBERING_PART, w_tag
from docx_table_converter.converter import apply_list
from docx_table_converter.mixed_overview import A, R, mixed_overview_plan, wp
from docx_table_converter.sap_section import normalize_employees
from docx_table_converter.validator import (
    NEW_TOC, expected_overview_pictures, main, sig, toc_field, validate,
)
from test_mixed_overview import mixed, picture
from test_toc_layout import paragraph, run, sub, wrapper


def bookmark(p):
    start = sub(p, 'bookmarkStart', id='1')
    start.set(w_tag('name'), '_Toc123')
    p.insert(1, start)
    sub(p, 'bookmarkEnd', id='1')


def write_package(path, body, *, numbered=False):
    root = etree.Element(w_tag('document'))
    root.append(deepcopy(body))
    styles = etree.Element(w_tag('styles'))
    for name in ('Heading1', 'Heading2', 'TOCHeading', 'TOC1', 'Margin'):
        style = sub(styles, 'style', styleId=name, type='paragraph')
        if name.startswith('Heading'):
            sub(sub(style, 'pPr'), 'outlineLvl', val=str(int(name[-1]) - 1))
    numbering = etree.Element(w_tag('numbering'))
    if numbered:
        abstract = sub(numbering, 'abstractNum', abstractNumId='7')
        sub(sub(abstract, 'lvl', ilvl='0'), 'numFmt', val='bullet')
        sub(sub(numbering, 'num', numId='7'), 'abstractNumId', val='7')
    rel_ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
    rels = etree.Element(f'{{{rel_ns}}}Relationships')
    etree.SubElement(rels, f'{{{rel_ns}}}Relationship', Id='rId4',
                     Target='media/image.png', Type=R + '/image')
    with ZipFile(path, 'w') as archive:
        archive.writestr('[Content_Types].xml',
                         '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        for name, xml in ((DOCUMENT_PART, root), (NUMBERING_PART, numbering),
                          ('word/styles.xml', styles), ('word/_rels/document.xml.rels', rels)):
            archive.writestr(name, etree.tostring(xml))
        archive.writestr('word/media/image.png', b'synthetic image payload')


def mixed_pair(mm=True):
    old, table, _, _, _ = mixed(mm)
    heading = table.findall(w_tag('tr'))[0].findall(w_tag('tc'))[1].find(w_tag('p'))
    bookmark(heading)
    new = deepcopy(old)
    table = new.find(w_tag('tbl'))
    plan = mixed_overview_plan(table)
    assert plan is not None
    for block in plan.blocks:
        new.insert(new.index(table), block)
    new.remove(table)
    if plan.anchor is not None:
        plan.anchor.getparent().replace(plan.anchor, plan.inline)
    levels = (etree.Element(w_tag('lvl')), etree.Element(w_tag('lvl')))
    normalize_employees(plan.group, None, levels, lambda *args: 7,
                        apply_list, tab_separated=plan.tab_separated)
    return old, new


def result(tmp_path, old, new, **options):
    source = tmp_path / 'source.docx'
    output = tmp_path / 'output.docx'
    write_package(source, old)
    write_package(output, new, numbered=True)
    hashes = (source.read_bytes(), output.read_bytes())
    report = validate(source, output, **options)
    assert hashes == (source.read_bytes(), output.read_bytes())
    return report, {c['name']: c['status'] for c in report['checks']}


@pytest.mark.parametrize('mm', [True, False])
def test_verified_mixed_picture_and_control(tmp_path, mm):
    old, new = mixed_pair(mm)
    before = sig(old)
    assert len(expected_overview_pictures(old)) == int(mm)
    assert sig(old) == before
    report, checks = result(tmp_path, old, new, sap_overview=True)
    assert report['integrity_passed'], report['checks']
    assert checks['Drawings'] == checks['TOC content controls'] == 'PASS'


def test_picture_authorization_opt_in(tmp_path):
    old, new = mixed_pair()
    report, checks = result(tmp_path, old, new)
    assert not report['integrity_passed']
    assert checks['Drawings'] == checks['Text and object sequence'] == 'FAIL'


@pytest.mark.parametrize('mutation', ['relationship', 'dimensions', 'identity', 'alt',
                                     'position', 'unverified_source'])
def test_overview_picture_corruption_detected(tmp_path, mutation):
    old, new = mixed_pair()
    inline = next(new.iter(wp('inline')))
    if mutation == 'relationship':
        next(inline.iter(f'{{{A}}}blip')).set(f'{{{R}}}embed', 'rId9')
    elif mutation == 'dimensions':
        inline.find(wp('extent')).set('cx', '501')
    elif mutation == 'identity':
        inline.find(wp('docPr')).set('id', '99')
    elif mutation == 'alt':
        inline.find(wp('docPr')).set('descr', 'Changed description')
    elif mutation == 'position':
        p = inline.getparent().getparent().getparent()
        new.insert(0, p)
    elif mutation == 'unverified_source':
        next(old.iter(wp('anchor'))).set('locked', '1')
        assert not expected_overview_pictures(old)
    report, checks = result(tmp_path, old, new, sap_overview=True)
    assert not report['integrity_passed']
    assert checks['Text and object sequence'] == 'FAIL'
    assert checks['Drawings'] == ('PASS' if mutation == 'position' else 'FAIL')


def test_unrelated_anchor_not_authorized(tmp_path):
    old, new = mixed_pair()
    anchor = picture(paragraph(old))
    anchor.find(wp('docPr')).set('id', '99')
    new.append(deepcopy(anchor.getparent().getparent().getparent()))
    outside = next(new.iter(wp('anchor')))
    outside.tag = wp('inline')
    assert len(expected_overview_pictures(old)) == 1
    report, checks = result(tmp_path, old, new, sap_overview=True)
    assert not report['integrity_passed'] and checks['Drawings'] == 'FAIL'


@pytest.mark.parametrize('mutation', ['id', 'gallery', 'lock', 'unwrap', 'format', 'frame'])
def test_toc_control_corruption_detected(tmp_path, mutation):
    old, new = mixed_pair(mm=False)
    control = new.find(w_tag('sdt'))
    props = control.find(w_tag('sdtPr'))
    if mutation == 'id':
        props.find(w_tag('id')).set(w_tag('val'), '999')
    elif mutation == 'gallery':
        next(props.iter(w_tag('docPartGallery'))).set(w_tag('val'), 'Other')
    elif mutation == 'lock':
        sub(props, 'lock', val='sdtLocked')
    elif mutation == 'unwrap':
        for p in list(control.find(w_tag('sdtContent'))):
            new.insert(new.index(control), p)
        new.remove(control)
    elif mutation == 'format':
        next(control.iter(w_tag('pStyle'))).set(w_tag('val'), 'Margin')
    elif mutation == 'frame':
        next(control.iter(w_tag('framePr'))).set(w_tag('hSpace'), '200')
    report, checks = result(tmp_path, old, new, sap_overview=True)
    assert not report['integrity_passed']
    assert checks['TOC content controls'] == 'FAIL'
    assert checks['Complex field preservation'] == 'PASS'
    assert checks['Text and object sequence'] == 'PASS'


def refresh_pair():
    old, table, control = wrapper(trailing=False)
    old.insert(0, control)
    old.remove(table)
    p = paragraph(old, 'Heading1')
    run(p, 't', 'Title')
    old.insert(0, p)
    p = paragraph(old, 'Heading2')
    run(p, 't', 'Process Overview')
    bookmark(p)
    old.insert(1, p)
    new = deepcopy(old)
    toc = toc_field(new)[0]
    toc['begin'].set(w_tag('dirty'), '1')
    toc['code'][0].text = NEW_TOC
    toc['code'][0].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return old, new


def test_authorized_refresh_preserves_control(tmp_path):
    old, new = refresh_pair()
    report, checks = result(tmp_path, old, new, sap_toc=True)
    assert report['integrity_passed'], report['checks']
    assert checks['TOC content controls'] == 'PASS'


def test_refresh_requires_authorization(tmp_path):
    old, new = refresh_pair()
    report, checks = result(tmp_path, old, new)
    assert not report['integrity_passed']
    assert checks['TOC content controls'] == checks['Complex field preservation'] == 'FAIL'


@pytest.mark.parametrize('mutation', ['id', 'page', 'pageref'])
def test_refresh_does_not_mask_other_changes(tmp_path, mutation):
    old, new = refresh_pair()
    control = new.find(w_tag('sdt'))
    if mutation == 'id':
        next(control.iter(w_tag('id'))).set(w_tag('val'), '999')
    elif mutation == 'page':
        list(control.iter(w_tag('t')))[-1].text = '999'
    else:
        list(control.iter(w_tag('instrText')))[-1].text = r' PAGEREF _Toc999 \h '
    report, checks = result(tmp_path, old, new, sap_toc=True)
    assert not report['integrity_passed'] and checks['TOC content controls'] == 'FAIL'


def test_cli_overview_option(tmp_path):
    old, new = mixed_pair()
    source = tmp_path / 'source.docx'
    output = tmp_path / 'output.docx'
    write_package(source, old)
    write_package(output, new, numbered=True)
    assert main(['--source', str(source), '--converted', str(output), '--sap-overview']) == 0


def test_single_cell_wrapper_preserves_control(tmp_path):
    old, table, control = wrapper()
    heading = paragraph(old, 'Heading1')
    run(heading, 't', 'Process Overview')
    bookmark(heading)
    old.insert(0, heading)
    new = deepcopy(old)
    table = new.find(w_tag('tbl'))
    cell = table.find(f"{w_tag('tr')}/{w_tag('tc')}")
    for block in list(cell):
        if block.tag != w_tag('tcPr'):
            new.insert(new.index(table), block)
    new.remove(table)
    report, checks = result(tmp_path, old, new)
    assert report['integrity_passed'], report['checks']
    assert checks['TOC content controls'] == 'PASS'


def test_missing_bookmark_target_still_fails(tmp_path):
    old, new = mixed_pair(mm=False)
    for body in (old, new):
        next(body.iter(w_tag('bookmarkStart'))).set(w_tag('name'), 'Other')
    report, checks = result(tmp_path, old, new, sap_overview=True)
    assert not report['integrity_passed']
    assert checks['TOC content controls'] == 'PASS'
    assert checks['Bookmark references'] == 'FAIL'


def test_partial_conversion_still_fails_table_free_check(tmp_path):
    old, new = mixed_pair()
    table = etree.Element(w_tag('tbl'))
    paragraph(sub(sub(table, 'tr'), 'tc'))
    old.append(table)
    new.append(deepcopy(table))
    report, checks = result(tmp_path, old, new, sap_overview=True)
    assert not report['integrity_passed']
    assert checks['Table-free main document'] == 'FAIL'
    assert checks['Drawings'] == checks['TOC content controls'] == 'PASS'
