"""Production presentation and preservation authorization regression fixtures."""
from copy import deepcopy
from io import BytesIO
from zipfile import ZipFile

import pytest
from docx import Document
from lxml import etree

from docx_table_converter import converter, final_presentation as final, validator
from docx_table_converter.package import DocxPackage
from test_converter import PNG, add_sap_cover, add_section_table, reference

w = final.w
xp = final.xp


def save_parts(path, parts):
    with ZipFile(path, 'w') as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


def load_parts(path):
    with DocxPackage(path) as package:
        return final.package_parts(package)


@pytest.fixture
def logo_doc(tmp_path, monkeypatch):
    """A synthetic logo with the same structural role, not a production hash."""
    monkeypatch.setattr(final, 'LOGO_SHA', final.sha(PNG))
    doc = Document()
    doc.sections[0].different_first_page_header_footer = True
    doc.sections[0].first_page_footer.paragraphs[0].text = '© SAP UCC Magdeburg'
    doc.add_paragraph('Cover content')
    picture = doc.add_paragraph().add_run().add_picture(BytesIO(PNG))
    picture._inline.docPr.set('descr', 'SAP_UniversityAlliances_scrn_R_pos_stac3')
    doc.add_heading('Step 1: Example', 2)
    path = tmp_path / 'source.docx'
    doc.save(path)
    return path


def relocate(src, dst):
    parts = load_parts(src)
    root = final.parse(parts[final.DOC])
    count, changes = final.relocate_logo(root, parts)
    assert count == 1
    changes[final.DOC] = final.serialize(root)
    save_parts(dst, parts | changes)
    return changes


def test_logo_relocation_exact_package_authorization(logo_doc, tmp_path):
    output = tmp_path / 'output.docx'
    changes = relocate(logo_doc, output)
    before, after = load_parts(logo_doc), load_parts(output)
    assert len(set(after) - set(before)) == 1
    assert all(before[k] == after[k] for k in before if k not in changes)
    assert validator.validate(logo_doc, output, sap_cover=True, sap_presentation=True)['integrity_passed']
    assert not validator.validate(logo_doc, output)['integrity_passed']


@pytest.mark.parametrize('mutation', ['footer_text', 'relationship', 'position', 'media', 'extra_part', 'duplicate_logo'])
def test_logo_projection_rejects_tampering(logo_doc, tmp_path, mutation):
    output = tmp_path / 'output.docx'
    changes = relocate(logo_doc, output)
    parts = load_parts(output)
    footer = next(k for k in changes if k.endswith('.xml') and 'footer' in k)
    rel = final.relpath(footer)
    if mutation == 'extra_part':
        parts['word/unrelated.xml'] = b'<unrelated/>'
    elif mutation == 'media':
        k = next(k for k in parts if k.startswith('word/media/'))
        parts[k] += b'changed'
    elif mutation == 'duplicate_logo':
        root = final.parse(parts[final.DOC]); old = final.parse(load_parts(logo_doc)[final.DOC])
        p = xp(old, './/w:p[.//wp:inline]')[0]
        xp(root, './w:body')[0].insert(1, deepcopy(p)); parts[final.DOC] = final.serialize(root)
    else:
        key = rel if mutation == 'relationship' else footer
        root = final.parse(parts[key])
        if mutation == 'footer_text':
            xp(root, './/w:t')[0].text = 'Changed copyright'
        elif mutation == 'position':
            xp(root, './/wp:positionV/wp:posOffset')[0].text = '100'
        else:
            root[0].set('Target', 'media/unapproved.png')
        parts[key] = final.serialize(root)
    save_parts(output, parts)
    assert not validator.validate(logo_doc, output, sap_cover=True, sap_presentation=True)['integrity_passed']


@pytest.mark.parametrize('mutation', ['wrong_hash', 'wrong_description', 'noncover'])
def test_unverified_logo_not_relocated(logo_doc, mutation):
    parts = load_parts(logo_doc); root = final.parse(parts[final.DOC])
    picture = xp(root, './/wp:docPr')[0]
    if mutation == 'wrong_hash':
        name = next(k for k in parts if k.startswith('word/media/')); parts[name] += b'x'
    elif mutation == 'wrong_description':
        picture.set('descr', 'Different image')
    else:
        p = next(picture.iterancestors(w('p'))); body = p.getparent(); body.remove(p); body.insert(-1, p)
    assert final.relocate_logo(root, parts) == (0, {})


def numbering_fixture():
    root = etree.Element(w('document')); body = etree.SubElement(root, w('body'))
    for i in (0, 1):
        p = etree.SubElement(body, w('p')); pp = etree.SubElement(p, w('pPr')); num = etree.SubElement(pp, w('numPr'))
        etree.SubElement(num, w('ilvl'), {w('val'): str(i)}); etree.SubElement(num, w('numId'), {w('val'): '1'})
    numbering = etree.Element(w('numbering')); abstract = etree.SubElement(numbering, w('abstractNum'), {w('abstractNumId'): '1'})
    for i, fmt, text, font in [(0, 'decimal', '%1.', 'Times New Roman'), (1, 'bullet', '•', 'Symbol')]:
        lvl = etree.SubElement(abstract, w('lvl'), {w('ilvl'): str(i)})
        for key, val in [('start', '1'), ('numFmt', fmt), ('lvlText', text)]:
            etree.SubElement(lvl, w(key), {w('val'): val})
        etree.SubElement(etree.SubElement(lvl, w('rPr')), w('rFonts'), {w('ascii'): font, w('hAnsi'): font})
    num = etree.SubElement(numbering, w('num'), {w('numId'): '1'}); etree.SubElement(num, w('abstractNumId'), {w('val'): '1'})
    return root, numbering


def test_decimal_fonts_preserve_symbols_and_semantics():
    root, num = numbering_fixture(); before = deepcopy(num)
    assert final.decimal_fonts(root, num, 'Arial') == 1
    assert final.decimal_fonts(root, num, 'Arial') == 0
    fonts = xp(num, './/w:rFonts/@w:ascii'); assert fonts == ['Arial', 'Symbol']
    xp(num, './/w:rFonts')[0].attrib.update(xp(before, './/w:rFonts')[0].attrib)
    assert validator.sig(num) == validator.sig(before)


def test_decimal_fonts_restrict_generated_ids():
    root, num = numbering_fixture()
    assert final.decimal_fonts(root, num, 'Arial', allowed_ids={'2'}) == 0
    assert final.decimal_fonts(root, num, 'Arial', allowed_ids={'1'}) == 1


@pytest.mark.parametrize('kind', ['override', 'linked', 'custom_label'])
def test_unsupported_numbering_unchanged(kind):
    root, num = numbering_fixture()
    if kind == 'override':
        etree.SubElement(etree.SubElement(num[-1], w('lvlOverride')), w('lvl'))
    elif kind == 'linked':
        etree.SubElement(num[0], w('numStyleLink'), {w('val'): 'SomeStyle'})
    else:
        xp(num, './/w:lvlText')[0].set(w('val'), '%1)')
    before = final.serialize(num)
    assert final.decimal_fonts(root, num, 'Arial') == 0
    assert final.serialize(num) == before


def test_toc_style_normalization_preserves_cache_and_non_toc_styles():
    doc = final.parse(f'<w:document xmlns:w="{final.NS["w"]}"><w:body><w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:instrText> TOC \\o "1-3" </w:instrText><w:t>Cached title</w:t></w:r></w:p></w:body></w:document>'.encode())
    styles = etree.Element(w('styles'))
    for name in ('TOC1', 'TOC2', 'Heading2'):
        style = etree.SubElement(styles, w('style'), {w('styleId'): name, w('type'): 'paragraph'})
        etree.SubElement(etree.SubElement(style, w('rPr')), w('rFonts'), {w('ascii'): 'Times New Roman'})
    before = final.serialize(doc); heading = final.serialize(styles[-1])
    assert final.toc_styles(doc, styles, 'Arial', '24') == 2
    assert final.toc_styles(doc, styles, 'Arial', '24') == 0
    assert final.serialize(doc) == before and final.serialize(styles[-1]) == heading


def test_converter_atomic_publication_and_generated_fonts(reference, tmp_path, monkeypatch):
    """Exercise actual converter publishing and validator on source layout tables."""
    monkeypatch.setattr(final, 'LOGO_SHA', final.sha(PNG))
    source = tmp_path / 'original.docx'; output = tmp_path / 'output.docx'
    doc = Document(); add_sap_cover(doc)
    doc.sections[0].different_first_page_header_footer = True
    doc.sections[0].first_page_footer.paragraphs[0].text = '© SAP UCC Magdeburg'
    picture = doc.add_paragraph().add_run().add_picture(BytesIO(PNG))
    picture._inline.docPr.set('descr', 'SAP_UniversityAlliances_scrn_R_pos_stac3')
    # A different image fingerprint is not necessary: its distinct description
    # and position outside the cover prevent classification as the logo.
    add_section_table(doc, overview=False); doc.save(source)
    # Use the minimal synthetic reference from the converter suite and isolate
    # the earlier layout pass; this test exercises the final stage itself.
    def earlier_pass(root, destination, ref, headings, generated_ids, **kwargs):
        for heading in headings:
            xp(heading, './w:pPr/w:pStyle')[0].set(w('val'), 'Heading2')
        return {}
    monkeypatch.setattr(converter, 'normalize_presentation', earlier_pass)
    monkeypatch.setattr(final, 'reference_profile', lambda styles: ('Arial', '24'))
    before = source.read_bytes()
    result = converter.convert(source, reference, output, [1, 2], normalize_presentation_layout=True)
    assert result['presentation_footer_logos_relocated'] == 1
    assert result['presentation_decimal_levels_normalized'] == 1
    assert source.read_bytes() == before
    assert validator.validate(source, output, sap_cover=True, sap_presentation=True)['integrity_passed']
    parts = load_parts(output); num = final.parse(parts[final.NUM]);
    font = xp(num, './w:abstractNum/w:lvl[w:numFmt/@w:val="decimal"]/w:rPr/w:rFonts')[-1]
    font.set(w('ascii'), 'Times New Roman'); parts[final.NUM] = final.serialize(num)
    tampered = tmp_path / 'tampered.docx'; save_parts(tampered, parts)
    check = validator.validate(source, tampered, sap_cover=True, sap_presentation=True)
    assert not check['integrity_passed']
    assert any(x['name'] == 'Generated decimal marker typography' and x['status'] == 'FAIL' for x in check['checks'])


def test_toc_validator_authorization(tmp_path):
    from docx.enum.style import WD_STYLE_TYPE
    from test_validator import element, OLD_TOC, NEW_TOC
    source = tmp_path / 'toc.docx'; output = tmp_path / 'updated.docx'
    doc = Document(); doc.add_heading('Title', 1)
    for name in ('TOC1', 'TOC2'):
        style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = 'Times New Roman'
    p = doc.add_paragraph(style='TOC1')
    p.add_run()._r.append(element('fldChar', fldCharType='begin'))
    instr = element('instrText'); instr.text = f' {OLD_TOC} '; p.add_run()._r.append(instr)
    p.add_run()._r.append(element('fldChar', fldCharType='separate'))
    link = element('hyperlink', anchor='Step'); run = element('r'); text = element('t')
    text.text = 'Process Overview'; run.append(text); link.append(run); p._p.append(link)
    p.add_run()._r.append(element('fldChar', fldCharType='end'))
    h = doc.add_heading('Process Overview', 2)
    h._p.insert(1, element('bookmarkStart', id='42', name='Step')); h._p.append(element('bookmarkEnd', id='42'))
    doc.save(source)
    parts = load_parts(source); root = final.parse(parts[final.DOC]); styles = final.parse(parts[final.STYLES])
    assert final.toc_styles(root, styles, 'Arial', '24') == 2
    xp(root, './/w:instrText')[0].text = f' {NEW_TOC} '
    xp(root, './/w:fldChar')[0].set(w('dirty'), 'true')
    parts.update({final.DOC: final.serialize(root), final.STYLES: final.serialize(styles)})
    save_parts(output, parts)
    assert validator.validate(source, output, sap_toc=True, sap_presentation=True)['integrity_passed']
    assert not validator.validate(source, output, sap_toc=True)['integrity_passed']
    for name in ('TOC1', 'Heading2'):
        changed = deepcopy(styles)
        st = xp(changed, f'./w:style[@w:styleId="{name}"]')[0]
        final.set_font(final.child(st, w('rPr')), 'Courier New', '20')
        save_parts(output, parts | {final.STYLES: final.serialize(changed)})
        result = validator.validate(source, output, sap_toc=True, sap_presentation=True)
        assert not result['integrity_passed']
        assert any(c['name'] == 'Existing word/styles.xml definitions' and c['status'] == 'FAIL' for c in result['checks'])


def test_authorized_xml_rejects_dtd():
    assert not final.same_xml(b'<a/>', b'<!DOCTYPE a><a/>')


@pytest.mark.parametrize('variant', ['zero_relative_size', 'nonzero_relative_size'])
def test_word2010_logo_anchor_variants(logo_doc, variant):
    parts = load_parts(logo_doc); root = final.parse(parts[final.DOC]); original = deepcopy(root)
    count, changes = final.relocate_logo(root, parts)
    assert count == 1
    footer = final.parse(next(data for name, data in changes.items() if name.endswith('.xml')))
    anchor = xp(footer, './/wp:anchor')[0]
    inline = xp(original, './/wp:inline')[0]
    # Copy the anchor structure, restoring its original main document embed ID.
    xp(anchor, './/a:blip')[0].set(final.q('r','embed'), xp(inline, './/a:blip/@r:embed')[0])
    inline.getparent().replace(inline, anchor)
    wp14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing'
    for outer, inner in [('sizeRelH', 'pctWidth'), ('sizeRelV', 'pctHeight')]:
        rel = etree.SubElement(anchor, f'{{{wp14}}}{outer}', relativeFrom='page')
        etree.SubElement(rel, f'{{{wp14}}}{inner}').text = '0' if variant == 'zero_relative_size' else '1'
    if variant == 'zero_relative_size':
        assert final.relocate_logo(original, parts)[0] == 1
    else:
        with pytest.raises(ValueError, match='relative logo sizing'):
            final.relocate_logo(original, parts)
