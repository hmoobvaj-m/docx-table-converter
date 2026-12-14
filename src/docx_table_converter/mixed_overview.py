"""Plan verified mixed SAP Process Overview and native TOC tables."""

import re
from copy import deepcopy
from dataclasses import dataclass

from lxml import etree

from .constants import NS, w_tag
from .sap_layout import row_shape, style, text
from .sap_instructional import validate_compatibility
from .sap_section import employee_group, employee_parts
from .toc_layout import W14, children_only, inline_frame, tags, valid_toc_control

WP = NS['wp']
WP14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def wp(name):
    return f'{{{WP}}}{name}'


def picture_inline(anchor):
    """Replace only verified positioning markup; copy the picture verbatim."""
    attrs = {'distT', 'distB', 'distL', 'distR', 'simplePos', 'relativeHeight',
             'behindDoc', 'locked', 'layoutInCell', 'allowOverlap',
             f'{{{WP14}}}anchorId', f'{{{WP14}}}editId'}
    if (anchor.text or '').strip() or set(anchor.attrib) != attrs or any(anchor.get(k) != v for k, v in {
        'simplePos': '0', 'behindDoc': '0', 'locked': '0',
        'layoutInCell': '1', 'allowOverlap': '1',
    }.items()):
        return None
    if any(not re.fullmatch(r'[0-9]+', anchor.get(k, '')) for k in
           ('distT', 'distB', 'distL', 'distR', 'relativeHeight')):
        return None
    if any(not re.fullmatch(r'[0-9A-Fa-f]{8}', anchor.get(f'{{{WP14}}}{k}', ''))
           for k in ('anchorId', 'editId')):
        return None
    if [n.tag for n in anchor] != [wp(k) for k in (
        'simplePos', 'positionH', 'positionV', 'extent', 'effectExtent',
        'wrapNone', 'docPr', 'cNvGraphicFramePr',
    )] + [f'{{{A}}}graphic']:
        return None
    simple, horizontal, vertical, extent, effect, wrap, docpr, locks, graphic = anchor
    if dict(simple.attrib) != {'x': '0', 'y': '0'} or len(simple) or wrap.attrib or len(wrap):
        return None
    for pos, relative in ((horizontal, 'column'), (vertical, 'paragraph')):
        if (dict(pos.attrib) != {'relativeFrom': relative} or len(pos) != 1
                or pos[0].tag != wp('posOffset') or pos[0].attrib or len(pos[0])
                or not re.fullmatch(r'-?[0-9]+', pos[0].text or '')):
            return None
    for node, names in ((extent, {'cx', 'cy'}), (effect, {'l', 't', 'r', 'b'})):
        if len(node) or set(node.attrib) != names or any(
            not re.fullmatch(r'[0-9]+', v) for v in node.attrib.values()
        ):
            return None
    if any(int(v) <= 0 for v in extent.attrib.values()):
        return None
    if any((n.text or '').strip() or (n.tail or '').strip()
           for node in (simple, horizontal, vertical, wrap)
           for n in node.iter() if n.tag != wp('posOffset')):
        return None
    if any((n.tail or '').strip() for n in (horizontal[0], vertical[0])):
        return None
    if graphic.attrib or len(graphic) != 1:
        return None
    data = graphic[0]
    if (data.tag != f'{{{A}}}graphicData' or dict(data.attrib) != {'uri': PIC}
            or len(data) != 1 or data[0].tag != f'{{{PIC}}}pic'):
        return None
    blips = list(graphic.iter(f'{{{A}}}blip'))
    relations = [(n, k, v) for n in anchor.iter() for k, v in n.attrib.items()
                 if k.startswith(f'{{{R}}}')]
    if (len(blips) != 1 or len(relations) != 1 or relations[0][0] is not blips[0]
            or relations[0][1] != f'{{{R}}}embed'
            or not re.fullmatch(r'rId[0-9]+', relations[0][2])):
        return None
    if set(docpr.attrib) - {'id', 'name', 'descr', 'title'} or not docpr.get('name') or len(docpr):
        return None
    if any(not isinstance(n.tag, str) or n.tag.startswith(w_tag('')) for n in graphic.iter()):
        return None
    result = etree.Element(wp('inline'))
    for k in ('distT', 'distB', 'distL', 'distR', f'{{{WP14}}}anchorId'):
        result.set(k, anchor.get(k))
    for node in (extent, effect, docpr, locks, graphic):
        result.append(deepcopy(node))
    result.tail = anchor.tail
    return result


LAYOUT_ATTRIBUTES = {
    'tblpPr': ('tblpY', 'horzAnchor', 'vertAnchor', 'rightFromText', 'leftFromText'),
    'tblW': ('type', 'w'),
    'tblLook': ('firstColumn', 'val', 'lastColumn', 'noVBand', 'lastRow', 'firstRow', 'noHBand'),
    'trHeight': ('hRule', 'val'),
    'tcW': ('type', 'w'),
    'gridSpan': ('val',),
    'gridAfter': ('val',),
    'wAfter': ('type', 'w'),
    'shd': ('color', 'val', 'fill', 'themeFillShade', 'themeFill'),
    'vAlign': ('val',),
    'tblLayout': ('type',),
    'tblHeader': (),
    'tcBorders': (),
    'left': ('val',),
}


def layout_properties(node, name, allowed, *, border=False):
    matches = node.findall(w_tag(name))
    if len(matches) > 1:
        return False
    for prop in matches:
        if prop.attrib or not children_only(prop, *allowed):
            return False
        for child in prop:
            if len(child) and not (border and child.tag == w_tag('tcBorders')
                                   and children_only(child, 'left') and len(child) == 1
                                   and not len(child[0]) and not child.attrib):
                return False
        if any((n.text or '').strip() or (n.tail or '').strip()
               or set(n.attrib) - tags(*LAYOUT_ATTRIBUTES.get(etree.QName(n).localname, ()))
               for n in prop.iter()):
            return False
    return True


@dataclass(frozen=True)
class MixedOverviewPlan:
    blocks: tuple
    group: tuple
    tab_separated: bool
    anchor: object = None
    inline: object = None


def mixed_overview_plan(table):
    """Authorize only the two verified mixed layouts; never mutate input."""
    parent = table.getparent()
    if parent is None or parent.tag != w_tag('body') or table.attrib:
        return None
    if not children_only(table, 'tblPr', 'tblGrid', 'tr'):
        return None
    grids = table.findall(w_tag('tblGrid'))
    rows = table.findall(w_tag('tr'))
    if len(grids) != 1 or len(rows) != 6:
        return None
    grid = grids[0]
    width = len(grid)
    if width not in (3, 4) or grid.attrib or any(
        c.tag != w_tag('gridCol') or len(c) or set(c.attrib) - tags('w') for c in grid
    ):
        return None
    mm = width == 4
    expected = ([((1, 3), 0), ((2, 1), 1), ((2, 1), 1)] + [((3,), 1)] * 3
                if mm else [((1, 2), 0), ((2, 1), 0)] + [((3,), 0)] * 4)
    if [row_shape(row, width) for row in rows] != expected:
        return None
    if not layout_properties(table, 'tblPr', ('tblpPr', 'tblW', 'tblLayout', 'tblLook')):
        return None
    cells = [row.findall(w_tag('tc')) for row in rows]
    containers = [table, grid, *grid, *rows, *(c for group in cells for c in group)]
    if any((n.text or '').strip() or (n.tail or '').strip() for n in containers):
        return None
    for row, group in zip(rows, cells):
        if (not children_only(row, 'trPr', 'tc') or set(row.attrib) - (
            tags('rsidR', 'rsidRPr', 'rsidTr', 'rsidRDefault', 'rsidP') | {W14+'paraId', W14+'textId'}
        ) or not layout_properties(row, 'trPr', ('gridAfter', 'wAfter', 'trHeight', 'tblHeader'))):
            return None
        for cell in group:
            if (cell.attrib or not children_only(cell, 'tcPr', 'p', 'sdt')
                    or not layout_properties(cell, 'tcPr', ('tcW', 'gridSpan', 'shd', 'vAlign', 'tcBorders'), border=True)):
                return None
    blocks = tuple(n for group in cells for cell in group for n in cell if n.tag != w_tag('tcPr'))
    if any((n.text or '').strip() or (n.tail or '').strip() for n in blocks):
        return None
    controls = list(table.iter(w_tag('sdt')))
    if len(controls) != 1 or controls[0].getparent() is not cells[5][0]:
        return None
    control = controls[0]
    last = [n for n in cells[5][0] if n.tag != w_tag('tcPr')]
    if [n.tag for n in last] != ([w_tag('sdt'), w_tag('p')] if mm else [w_tag('p'), w_tag('sdt'), w_tag('p')]):
        return None
    if any(any(n.tag != w_tag('pPr') for n in p) for p in last if p is not control):
        return None
    if not valid_toc_control(control, framed=not mm):
        return None
    heading = cells[0][1].findall(w_tag('p'))
    if (len(heading) != 1 or style(heading[0]) != 'Heading1' or text(heading[0]).casefold() != 'process overview'
            or text(cells[0][0]) or not re.match(r'^Learning Objective\b', text(cells[1][0]), re.I)
            or not re.match(r'^Time\b', text(cells[1][1]), re.I)):
        return None
    if any(text(c) or any(n.tag != w_tag('pPr') for p in c.findall(w_tag('p')) for n in p)
           for c in cells[2]):
        return None
    forbidden = tags('numPr', 'sectPr', 'ins', 'del', 'moveFrom', 'moveTo', 'pPrChange', 'rPrChange',
                     'tblPrChange', 'trPrChange', 'tcPrChange', 'cellIns', 'cellDel', 'cellMerge',
                     'customXml', 'object', 'txbxContent', 'vMerge', 'hMerge', 'tbl')
    if any(n.tag in forbidden for n in table.iterdescendants()):
        return None
    frames = list(table.iter(w_tag('framePr')))
    if (mm and frames) or (not mm and (len(frames) != 3 or any(not inline_frame(f) for f in frames)
            or frames[0].getparent().getparent() is not heading[0])):
        return None
    anchors = list(table.iter(wp('anchor')))
    anchor = inline = None
    if mm:
        if len(anchors) != 1:
            return None
        anchor = anchors[0]
        drawing = anchor.getparent()
        run = drawing.getparent()
        paragraph = run.getparent()
        if (drawing.tag != w_tag('drawing') or len(drawing) != 1 or drawing.attrib
                or run.tag != w_tag('r') or not children_only(run, 'rPr', 'drawing')
                or paragraph.tag != w_tag('p') or not children_only(paragraph, 'pPr', 'r')
                or len(paragraph.findall(w_tag('r'))) != 1 or paragraph.getparent() is not cells[3][0]):
            return None
        inline = picture_inline(anchor)
        if inline is None:
            return None
    elif anchors:
        return None
    # Reuse existing compatibility validation on a read-only projection.
    projection = deepcopy(table)
    for n in list(projection.iter(wp('anchor'))):
        n.getparent().replace(n, deepcopy(inline))
    try:
        validate_compatibility(projection)
        group = employee_group(table, tab_separated=mm)
        if not group or len(employee_parts(group, tab_separated=mm)[0]) != (9 if mm else 2):
            return None
    except ValueError:
        return None
    return MixedOverviewPlan(blocks, group, mm, anchor, inline)


def plan_mixed_overview(table):
    plan = mixed_overview_plan(table)
    if plan is None:
        raise ValueError('Unsupported mixed SAP Process Overview and TOC layout.')
    return [(node, None) for node in plan.blocks]
