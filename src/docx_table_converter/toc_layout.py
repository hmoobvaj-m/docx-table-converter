"""Recognize and linearize verified single-cell SAP TOC wrappers."""

import re

from .constants import w_tag


OLD_TOC = r'TOC \o "1-3" \h \z \u'
W14 = '{http://schemas.microsoft.com/office/word/2010/wordml}'


def tags(*names):
    return {w_tag(name) for name in names}


def children_only(node, *names):
    return all(child.tag in tags(*names) for child in node)


def properties(node, name, allowed):
    """Only discard known, leaf-level table layout properties."""
    matches = node.findall(w_tag(name))
    return len(matches) <= 1 and all(
        not prop.attrib
        and children_only(prop, *allowed)
        and all(not len(c) and all(a.startswith(w_tag('')) for a in c.attrib)
                for c in prop)
        and all(not (n.text or '').strip() and not (n.tail or '').strip()
                for n in prop.iter())
        for prop in matches
    )


def valid_fields(control):
    """Require a complete outer TOC and only nested PAGEREF fields."""
    stack = []
    outer = nested = 0
    for node in control.iter():
        if node.tag == w_tag('instrText'):
            if not stack or stack[-1][1]:
                return False
            stack[-1][0].append(node.text or '')
        elif node.tag == w_tag('fldChar'):
            kind = node.get(w_tag('fldCharType'))
            if kind == 'begin':
                if len(stack) >= 2 or (stack and not stack[-1][1]):
                    return False
                stack.append([[], False])
            elif kind == 'separate' and stack and not stack[-1][1]:
                stack[-1][1] = True
            elif kind == 'end' and stack and stack[-1][1]:
                code = ''.join(stack.pop()[0]).strip()
                if stack:
                    if not re.fullmatch(r'PAGEREF\s+_Toc\d+\s+\\h', code):
                        return False
                    nested += 1
                else:
                    if code != OLD_TOC:
                        return False
                    outer += 1
            else:
                return False
    return not stack and outer == 1 and nested > 0


def inline_frame(frame):
    """Recognize only the observed inline-aligned frame properties."""
    return (
        frame.tag == w_tag('framePr')
        and frame.getparent().tag == w_tag('pPr')
        and frame.getparent().getparent().tag == w_tag('p')
        and not len(frame)
        and not (frame.text or '').strip()
        and not (frame.tail or '').strip()
        and dict(frame.attrib) == {w_tag(k): v for k, v in {
            'hSpace': '0', 'wrap': 'auto', 'vAnchor': 'margin',
            'hAnchor': 'text', 'yAlign': 'inline',
        }.items()}
    )


def valid_toc_control(control, *, framed=False):
    """Validate a native TOC, preserving its complete original XML."""
    if control.attrib or [n.tag for n in control] not in (
        [w_tag('sdtPr'), w_tag('sdtContent')],
        [w_tag('sdtPr'), w_tag('sdtEndPr'), w_tag('sdtContent')],
    ):
        return False
    props = control[0]
    content = control[-1]
    if not children_only(props, 'rPr', 'id', 'docPartObj'):
        return False
    docparts = props.findall(w_tag('docPartObj'))
    ids = props.findall(w_tag('id'))
    if len(docparts) != 1 or len(ids) != 1 or not re.fullmatch(r'-?\d+', ids[0].get(w_tag('val'), '')):
        return False
    part = docparts[0]
    if [n.tag for n in part] != [w_tag('docPartGallery'), w_tag('docPartUnique')]:
        return False
    if part[0].get(w_tag('val')) != 'Table of Contents':
        return False
    # Allow only the observed text, field, hyperlink and formatting markup.
    allowed = tags('sdt', 'sdtPr', 'sdtEndPr', 'sdtContent', 'docPartObj',
                   'docPartGallery', 'docPartUnique', 'id', 'p', 'pPr', 'pStyle',
                   'r', 'rPr', 'rStyle', 'rFonts', 'b', 'bCs', 'color', 'sz',
                   'szCs', 'lang', 'noProof', 'webHidden', 't', 'tab', 'hyperlink',
                   'fldChar', 'instrText')
    if not len(content) or not children_only(content, 'p'):
        return False
    if framed:
        allowed |= tags('framePr', 'lastRenderedPageBreak')
        frames = list(control.iter(w_tag('framePr')))
        if len(content) < 2 or len(frames) != 2 or any(
            not inline_frame(frame)
            or frame.getparent().getparent() is not content[index]
            for index, frame in enumerate(frames)
        ):
            return False
    if any(n.tag not in allowed for n in control.iter()):
        return False
    if framed and (any(n.tag != w_tag('pPr') for n in content[0])
                   or content[0].find(f"{w_tag('pPr')}/{w_tag('pStyle')}") is None
                   or content[0].find(f"{w_tag('pPr')}/{w_tag('pStyle')}").get(w_tag('val')) != 'TOCHeading'):
        return False
    first = content[1] if framed else content[0]
    title = ''.join(n.text or '' for n in first.iter(w_tag('t'))).strip()
    if title != 'Table of Contents' or first.find(f"{w_tag('pPr')}/{w_tag('pStyle')}") is None:
        return False
    if first.find(f"{w_tag('pPr')}/{w_tag('pStyle')}").get(w_tag('val')) != 'TOCHeading':
        return False
    if not valid_fields(control):
        return False
    return True


def toc_wrapper_nodes(table):
    """Return original body-level blocks, or None for unsupported structures."""
    parent = table.getparent()
    if parent is None or parent.tag != w_tag('body') or table.attrib:
        return None
    if not children_only(table, 'tblPr', 'tblGrid', 'tr'):
        return None
    rows = table.findall(w_tag('tr'))
    grids = table.findall(w_tag('tblGrid'))
    if len(rows) != 1 or len(grids) != 1:
        return None
    grid = grids[0]
    if grid.attrib or len(grid) != 1 or grid[0].tag != w_tag('gridCol') or len(grid[0]):
        return None
    if set(grid[0].attrib) - tags('w'):
        return None
    row = rows[0]
    if set(row.attrib) - (tags('rsidR', 'rsidRPr', 'rsidTr', 'rsidRDefault', 'rsidP') | {W14+'paraId', W14+'textId'}):
        return None
    cells = row.findall(w_tag('tc'))
    if len(cells) != 1 or not children_only(row, 'trPr', 'tc'):
        return None
    cell = cells[0]
    if cell.attrib or not children_only(cell, 'tcPr', 'sdt', 'p'):
        return None
    if not (properties(table, 'tblPr', ('tblpPr', 'tblW', 'tblLook'))
            and properties(row, 'trPr', ('tblHeader', 'trHeight'))
            and properties(cell, 'tcPr', ('tcW', 'shd', 'vAlign'))):
        return None
    blocks = [n for n in cell if n.tag != w_tag('tcPr')]
    if [n.tag for n in blocks] not in ([w_tag('sdt')], [w_tag('sdt'), w_tag('p')]):
        return None
    # These containers disappear; do not silently discard text or markup.
    if any((n.text or '').strip() or (n.tail or '').strip()
           for n in (table, grid, grid[0], row, cell, *blocks)):
        return None
    control = blocks[0]
    if not valid_toc_control(control):
        return None
    for p in blocks[1:]:
        if not children_only(p, 'pPr') or any(n.tag not in tags('p', 'pPr', 'pStyle', 'jc', 'rPr', 'rFonts', 'b', 'sz') for n in p.iter()):
            return None
        if any((n.text or '').strip() for n in p.iter()):
            return None
    return blocks


def plan_toc_wrapper(table):
    nodes = toc_wrapper_nodes(table)
    if nodes is None:
        raise ValueError('Unsupported SAP TOC wrapper.')
    return [(node, None) for node in nodes]
