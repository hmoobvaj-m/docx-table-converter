"""Conservative, explicit selection of simple DOCX label/value tables.
Requires lxml. Run --help for usage. No Word installation required.
"""
from argparse import ArgumentParser
from copy import deepcopy
from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZipFile
import os
import sys
from lxml import etree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
DOC = 'word/document.xml'
NUM = 'word/numbering.xml'
RELS = 'word/_rels/document.xml.rels'
TYPES = '[Content_Types].xml'
NUM_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'
NS = {'w': W}


def q(name):
    return f'{{{W}}}{name}'


def node(name, **attrs):
    return ET.Element(q(name), {q(k): str(v) for k, v in attrs.items()})


def parse(data):
    return ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))


def dump(root):
    return ET.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def load(path):
    with ZipFile(path) as z:
        names = z.namelist()
        if len(names) != len(set(names)):
            raise ValueError('Duplicate package entries; review manually.')
        return {name: z.read(name) for name in names}


def text(p):
    return ''.join(p.xpath('.//w:t/text()', namespaces=NS))


def tables(doc):
    return doc.xpath('/w:document/w:body/w:tbl', namespaces=NS)


def cell_paragraphs(cell):
    return cell.findall(q('p'))


def plan(table):
    # A narrow safe subset. Selection is an explicit semantic decision by the user.
    forbidden = ('gridSpan', 'vMerge', 'hMerge', 'gridBefore', 'gridAfter',
                 'tblHeader', 'ins', 'del', 'moveFrom', 'moveTo', 'sdt',
                 'customXml', 'pPrChange', 'tcPrChange', 'trPrChange',
                 'tblPrChange', 'cellIns', 'cellDel', 'cellMerge', 'sectPr',
                 'numPr', 'framePr')
    for tag in forbidden:
        if table.find(f'.//{q(tag)}') is not None:
            raise ValueError(f'Unsupported feature: {tag}')
    if table.xpath('.//*[local-name()="anchor"]'):
        raise ValueError('Floating image in table; review its layout manually.')
    if table.xpath('.//*[local-name()="AlternateContent"]'):
        raise ValueError('AlternateContent inside table; review manually.')
    if table.find(f'.//{q("tbl")}') is not None:
        raise ValueError('Nested tables are not supported.')
    if any(x.tag not in {q('tblPr'), q('tblGrid'), q('tr')} for x in table):
        raise ValueError('Unexpected table-level content.')
    result = []
    for row in table.findall(q('tr')):
        if any(x.tag not in {q('trPr'), q('tc'), q('tblPrEx')} for x in row):
            raise ValueError('Unexpected row-level content.')
        cells = row.findall(q('tc'))
        if len(cells) != 2:
            raise ValueError('Expected exactly two cells per row.')
        for cell in cells:
            if any(x.tag not in {q('tcPr'), q('p')} for x in cell):
                raise ValueError('Unexpected cell-level content.')
        labels, values = map(cell_paragraphs, cells)
        if len(labels) != 1 or not text(labels[0]).strip():
            raise ValueError('Expected one nonempty label paragraph per row.')
        if not values:
            raise ValueError('Missing value paragraphs.')
        result.append((labels[0], 0))
        for p in values:
            # Retain empty paragraphs as-is, without adding an empty bullet.
            has_content = any(x.tag != q('pPr') for x in p)
            result.append((p, 1 if has_content else None))
    if not result:
        raise ValueError('Empty table.')
    return result


def reference_definition(path):
    package = load(path)
    doc, numbering = parse(package[DOC]), parse(package[NUM])
    # Use the first actual two-level numbered/bullet list, as in the ADA reference.
    for p in doc.xpath('/w:document/w:body/w:p[w:pPr/w:numPr]', namespaces=NS):
        props = p.find(f'{q("pPr")}/{q("numPr")}')
        num_id = props.find(q('numId'))
        if num_id is None:
            continue
        for num in numbering.findall(q('num')):
            if num.get(q('numId')) != num_id.get(q('val')):
                continue
            aid = num.find(q('abstractNumId')).get(q('val'))
            for abstract in numbering.findall(q('abstractNum')):
                if abstract.get(q('abstractNumId')) != aid:
                    continue
                levels = {x.get(q('ilvl')): x for x in abstract.findall(q('lvl'))}
                if all(str(i) in levels and levels[str(i)].find(q('numFmt')) is not None
                       and levels[str(i)].find(q('numFmt')).get(q('val')) == fmt
                       for i, fmt in [(0, 'decimal'), (1, 'bullet')]):
                    # Import only the two needed levels, with no external style links.
                    out = node('abstractNum', abstractNumId=0)
                    out.append(node('multiLevelType', val='multilevel'))
                    for i in ('0', '1'):
                        lvl = deepcopy(levels[i])
                        for tag in ('pStyle', 'lvlPicBulletId'):
                            if lvl.find(q(tag)) is not None:
                                raise ValueError('Reference level has external style/picture dependencies.')
                        out.append(lvl)
                    return out
    raise ValueError('No matching two-level list found in reference.')


def next_id(root, tag, attr, minimum):
    return max([minimum - 1] + [int(x.get(q(attr))) for x in root.findall(q(tag))]) + 1


def numbering_part(package):
    rels = parse(package[RELS]) if RELS in package else ET.Element(f'{{{R}}}Relationships', nsmap={None: R})
    matches = [x for x in rels if x.get('Type') == NUM_REL]
    if NUM in package:
        if len(matches) != 1 or matches[0].get('Target') not in ('numbering.xml', '/word/numbering.xml'):
            raise ValueError('Nonstandard numbering relationship; review manually.')
        return parse(package[NUM]), {}
    if matches:
        raise ValueError('Nonstandard or missing numbering part; review manually.')
    used = {x.get('Id') for x in rels}
    i = 1
    while f'rId{i}' in used:
        i += 1
    ET.SubElement(rels, f'{{{R}}}Relationship', Id=f'rId{i}', Type=NUM_REL, Target='numbering.xml')
    types = parse(package[TYPES])
    if any(x.get('PartName') == '/' + NUM for x in types):
        raise ValueError('Unexpected existing numbering content type.')
    ET.SubElement(types, f'{{{CT}}}Override', PartName='/' + NUM,
                  ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml')
    return ET.Element(q('numbering'), nsmap=NS), {RELS: dump(rels), TYPES: dump(types)}


def apply_list(p, num_id, level, abstract):
    if level is None:
        return
    props = p.find(q('pPr'))
    if props is None:
        props = node('pPr')
        p.insert(0, props)
    # numPr follows these paragraph properties in the OOXML schema.
    before = {q(x) for x in ('pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl')}
    idx = 0
    while idx < len(props) and props[idx].tag in before:
        idx += 1
    np = node('numPr')
    np.append(node('ilvl', val=level))
    np.append(node('numId', val=num_id))
    props.insert(idx, np)
    # If explicit indentation exists, align its list-related dimensions with reference.
    # Other dimensions, e.g. right indent, stay intact.
    ind = props.find(q('ind'))
    if ind is not None:
        lvl = abstract.xpath('w:lvl[@w:ilvl=$n]', namespaces=NS, n=str(level))[0]
        ref_ind = lvl.find(f'{q("pPr")}/{q("ind")}')
        if ref_ind is not None:
            for attr in ('left', 'start', 'leftChars', 'startChars', 'firstLine', 'firstLineChars', 'hanging', 'hangingChars'):
                ind.attrib.pop(q(attr), None)
            ind.attrib.update(ref_ind.attrib)


def signature(element):
    # Compare expanded names, attributes and content; ignore serialization prefixes.
    return (element.tag, tuple(sorted(element.attrib.items())), element.text,
            tuple((signature(c), c.tail) for c in element))


def paragraph_content(doc):
    return [tuple(signature(c) for c in p if c.tag != q('pPr'))
            for p in doc.xpath('//w:p', namespaces=NS)]


def media_hashes(package):
    return {k: sha256(v).hexdigest() for k, v in package.items() if k.startswith('word/media/')}


def convert(source, reference, output, selected):
    if output.exists() or output.resolve() in (source.resolve(), reference.resolve()):
        raise ValueError('Output must be a new file, not an existing document.')
    package = load(source)
    if any(k.startswith('_xmlsignatures/') for k in package):
        raise ValueError('Digitally signed package; editing would invalidate signatures.')
    doc = parse(package[DOC])
    original = paragraph_content(doc)
    ts = tables(doc)
    if not selected or any(i < 1 or i > len(ts) for i in selected):
        raise ValueError('Choose valid table numbers from --inspect.')
    plans = [(ts[i-1], plan(ts[i-1])) for i in sorted(set(selected))]
    numbering, changes = numbering_part(package)
    abstract = reference_definition(reference)
    aid = next_id(numbering, 'abstractNum', 'abstractNumId', 0)
    abstract.set(q('abstractNumId'), str(aid))
    # Abstract definitions precede concrete numbering instances.
    idx = next((i for i, c in enumerate(numbering) if c.tag in {q('num'), q('numIdMacAtCleanup')}), len(numbering))
    numbering.insert(idx, abstract)
    for table, paragraphs in plans:
        nid = next_id(numbering, 'num', 'numId', 1)
        num = node('num', numId=nid)
        num.append(node('abstractNumId', val=aid))
        idx = next((i for i, c in enumerate(numbering) if c.tag == q('numIdMacAtCleanup')), len(numbering))
        numbering.insert(idx, num)
        parent = table.getparent()
        idx = parent.index(table)
        for p, level in paragraphs:
            apply_list(p, nid, level, abstract)
            parent.insert(idx, p)  # Move the original paragraph, not its text.
            idx += 1
        parent.remove(table)
    changes.update({DOC: dump(doc), NUM: dump(numbering)})
    after = dict(package, **changes)
    if paragraph_content(parse(after[DOC])) != original:
        raise ValueError('Paragraph content or reading-order integrity check failed.')
    if media_hashes(after) != media_hashes(package):
        raise ValueError('Image integrity check failed.')
    output.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=output.parent, delete=False) as tmp:
        temporary = Path(tmp.name)
    try:
        with ZipFile(temporary, 'w') as z:
            from zipfile import ZIP_DEFLATED
            for name, data in after.items():
                z.writestr(name, data, compress_type=ZIP_DEFLATED)
        if load(temporary) != after:
            raise ValueError('Package round-trip verification failed.')
        # Exclusive creation avoids overwriting a file created during processing.
        with output.open('xb') as dst, temporary.open('rb') as src:
            from shutil import copyfileobj
            copyfileobj(src, dst)
    finally:
        temporary.unlink(missing_ok=True)
    print(f'Converted {len(plans)} table(s). Remaining top-level body tables: {len(tables(doc))}.')
    print(f'All original paragraph content preserved; {len(media_hashes(package))} media parts byte-identical.')
    print('Modified/new package parts: ' + ', '.join(sorted(changes)))
    print(f'Saved: {output}\nVisual and screen-reader review still required.')


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('--inspect', action='store_true', help='List top-level body tables without writing a file.')
    parser.add_argument('--reference', type=Path)
    parser.add_argument('--output', type=Path)
    parser.add_argument('--tables', type=int, nargs='+', help='1-based top-level table numbers, confirmed label/value tables only.')
    args = parser.parse_args()
    if args.inspect:
        doc = parse(load(args.source)[DOC])
        ts = tables(doc)
        print(f'Top-level body tables: {len(ts)}; all main-document tables: {len(doc.xpath("//w:tbl", namespaces=NS))}')
        for i, table in enumerate(ts, 1):
            rows = table.findall(q('tr'))
            print(f'\nTable {i}: {len(rows)} row(s)')
            for row in rows[:4]:
                print('  ' + ' | '.join(text(c).replace('\n', ' ')[:100] for c in row.findall(q('tc'))))
            try:
                plan(table)
                print('  Structural check: eligible IF confirmed to be label/value.')
            except ValueError as exc:
                print(f'  Review required: {exc}')
    else:
        if not (args.reference and args.output and args.tables):
            parser.error('Conversion requires --reference, --output and --tables.')
        convert(args.source, args.reference, args.output, args.tables)


if __name__ == '__main__':
    try:
        main()
    except (ValueError, OSError, KeyError, ET.XMLSyntaxError) as exc:
        print(f'Error: {exc}', file=sys.stderr)
        sys.exit(1)
