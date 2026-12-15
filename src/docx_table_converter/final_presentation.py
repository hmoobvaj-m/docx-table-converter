"""Narrow, source-verifiable final SAP presentation transformations.

The supported corpus uses Arial 12 pt and an identical approved cover logo.
No field content, list semantics or media binaries are modified.
"""
import hashlib
import posixpath
import re
from copy import deepcopy

from lxml import etree as E

NS = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'wp':'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
      'a':'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
IMAGE_REL = NS['r'] + '/image'
FOOTER_REL = NS['r'] + '/footer'
LOGO_SHA = '802c0ec51c4e17594b2fe31fe7fa84b576744be78e7c4283ceca3e6c1a6e28ee'
DOC, STYLES, NUM = 'word/document.xml', 'word/styles.xml', 'word/numbering.xml'
ORDER = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split()

def q(prefix, local): return '{'+NS[prefix]+'}'+local

def w(local): return q('w',local)

def xp(node, expr): return node.xpath(expr,namespaces=NS)

def require(condition, message):
    if not condition: raise ValueError(message)

def sha(data): return hashlib.sha256(data).hexdigest()

def parse(data):
    root = E.fromstring(data, E.XMLParser(resolve_entities=False, no_network=True,
                                         load_dtd=False, recover=False))
    require(not root.getroottree().docinfo.doctype, 'Unexpected DTD in package XML')
    return root

def serialize(node): return E.tostring(node,encoding='UTF-8',xml_declaration=True,standalone=True)

def one(values, message):
    require(len(values)==1,message)
    return values[0]

def child(parent, tag, order=None):
    nodes=parent.findall(tag)
    require(len(nodes)<=1,'Duplicate property '+tag)
    if nodes: return nodes[0]
    n=E.Element(tag)
    if order:
        index=order.index(E.QName(tag).localname)
        parent.insert(next((i for i,c in enumerate(parent) if E.QName(c).localname in order and order.index(E.QName(c).localname)>index),len(parent)),n)
    else: parent.append(n)
    return n

def set_font(rpr, font, size=None):
    f=child(rpr,w('rFonts'),ORDER)
    before=dict(f.attrib)
    for k in ('ascii','hAnsi'):
        f.attrib.pop(w(k+'Theme'),None)
        f.set(w(k),font)
    changed=before!=dict(f.attrib)
    if size is not None:
        for name in ('sz','szCs'):
            node=child(rpr,w(name),ORDER)
            changed |= node.get(w('val'))!=size
            node.set(w('val'),size)
    return int(changed)

def reference_profile(s):
    normal=one(xp(s,'./w:style[@w:styleId="Normal"]'),'Reference Normal style missing')
    fonts=one(xp(normal,'./w:rPr/w:rFonts'),'Reference Normal font missing')
    font=fonts.get(w('ascii'))
    require(font and fonts.get(w('hAnsi'))==font,'Reference Latin fonts disagree')
    size=one(xp(s,'./w:docDefaults/w:rPrDefault/w:rPr/w:sz/@w:val'),'Reference body size missing')
    return font,size

def toc_styles(doc,styles,font,size):
    # The cache remains byte-for-byte unchanged. Native styles survive refresh.
    entries={x for x in xp(doc,'.//w:p/w:pPr/w:pStyle/@w:val') if re.fullmatch(r'TOC[1-9]',x)}
    if not entries: return 0
    # Only actual generated native TOCs are eligible.
    require(any(re.match(r'\s*TOC\b',x) for x in xp(doc,'.//w:instrText/text()')),'TOC styles used without native field')
    count=0
    # Set existing unused levels too, so a subsequent refresh remains consistent.
    for st in xp(styles,'./w:style'):
        sid=st.get(w('styleId'),'')
        if not re.fullmatch(r'TOC[1-9]',sid) or st.get(w('type'))!='paragraph': continue
        rp=child(st,w('rPr'))
        count+=set_font(rp,font,size)
    # Require every used entry style to exist. Do not fabricate style IDs.
    require(entries <= set(xp(styles,'./w:style/@w:styleId')),'Missing used TOC style')
    return count

def decimal_fonts(doc,numbering,font, *, allowed_ids=None):
    # Only explicit decimal levels used by the body; never touch symbol bullets,
    # numbering IDs, restarts, overrides, indents, formats, or level text.
    uses=set()
    for p in xp(doc,'./w:body//w:p[w:pPr/w:numPr/w:numId]'):
        nid=one(xp(p,'./w:pPr/w:numPr/w:numId/@w:val'),'Ambiguous numId')
        level=xp(p,'./w:pPr/w:numPr/w:ilvl/@w:val') or ['0']
        if nid != '0' and (allowed_ids is None or nid in allowed_ids):
            uses.add((nid,one(level,'Ambiguous level')))
    nums={n.get(w('numId')):n for n in numbering.findall(w('num'))}
    abstracts={n.get(w('abstractNumId')):n for n in numbering.findall(w('abstractNum'))}
    targets={}
    for nid,level in uses:
        if nid not in nums or not re.fullmatch(r'[0-8]', level): continue
        num=nums[nid]
        # Skip overrides and linked styles rather than guessing effective levels.
        if xp(num,'./w:lvlOverride/w:lvl'): continue
        aid=one(xp(num,'./w:abstractNumId/@w:val'),'Ambiguous abstractNumId')
        abstract=abstracts.get(aid)
        if abstract is None or xp(abstract,'./w:numStyleLink | ./w:styleLink'): continue
        lvls=[x for x in abstract.findall(w('lvl')) if x.get(w('ilvl'))==level]
        if len(lvls)!=1: continue
        lvl=lvls[0]
        if xp(lvl,'./w:numFmt/@w:val')!=['decimal'] or xp(lvl,'./w:lvlText/@w:val')!=['%'+str(int(level)+1)+'.']: continue
        if xp(lvl,'./w:lvlPicBulletId | ./w:rPr/w:rPrChange'): continue
        targets[(aid,level)]=lvl
    return sum(set_font(child(lvl,w('rPr')),font) for lvl in targets.values())

def relpath(part): return posixpath.join(posixpath.dirname(part),'_rels',posixpath.basename(part)+'.rels')

def target_path(part,rel,expected):
    require(rel.get('Type')==expected and rel.get('TargetMode','Internal')=='Internal','Unexpected relationship type/mode')
    t=rel.get('Target','')
    require(t and not t.startswith('/') and '\\' not in t,'Unexpected relationship target')
    p=posixpath.normpath(posixpath.join(posixpath.dirname(part),t))
    require(p.startswith('word/'),'Relationship escapes word package')
    return p

def relationship(rels,rid): return one([r for r in rels if r.get('Id')==rid],'Missing or duplicate relationship '+rid)

def cover_logo(doc,parts, *, source=False):
    body=one(xp(doc,'./w:body'),'Missing body')
    headings=xp(body,'./w:p[w:pPr/w:pStyle/@w:val="Heading2"]')
    if source and body.findall(w('tbl')):
        from .classifier import classify_table
        tables = body.findall(w('tbl'))
        if len(tables) < 2 or classify_table(tables[0])["kind"] != "SAP_COVER_PAGE":
            return None
        # Only the verified leading cover table and direct cover paragraphs.
        candidates = [p for node in list(body)[:body.index(tables[1])]
                      for p in ([node] if node.tag == w('p') else
                                list(node.iter(w('p'))) if node is tables[0] else [])]
    elif headings:
        candidates = list(body)[:body.index(headings[0])]
    else:
        return None
    if relpath(DOC) not in parts:
        return None
    rels=parse(parts[relpath(DOC)])
    found=[]
    for p in candidates:
        if p.tag!=w('p') or xp(p,'.//w:t | .//w:tab | .//w:fldChar | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:object | .//w:pict | .//w:pPrChange | .//w:rPrChange | .//w:sectPr | .//w:numPr'): continue
        runs=p.findall(w('r'))
        if not runs or any(c.tag not in {w('pPr'),w('r')} for c in p): continue
        if len(runs) != 1:
            from .presentation import break_run
            if not source or not all(break_run(r) for r in runs[1:]):
                continue
        run=runs[0]
        if any(c.tag not in {w('rPr'),w('drawing')} for c in run): continue
        drawing=run.find(w('drawing'))
        if drawing is None or len(drawing)!=1 or len(run.findall(w('drawing')))!=1: continue
        shape=drawing[0]
        if shape.tag not in {q('wp','inline'),q('wp','anchor')}: continue
        embeds=xp(shape,'.//a:blip/@r:embed')
        allrefs=[v for c in shape.iter() for k,v in c.attrib.items() if k.startswith('{'+NS['r']+'}')]
        if len(embeds)!=1 or embeds!=allrefs: continue
        target=target_path(DOC,relationship(rels,embeds[0]),IMAGE_REL)
        if target not in parts or sha(parts[target])!=LOGO_SHA: continue
        dp=one(xp(shape,'./wp:docPr'),'Logo docPr missing')
        # Require the known media AND either explicit decorative semantics or the
        # source's exact logo description. Names and filenames are not used.
        if not (dp.get('descr')=='SAP_UniversityAlliances_scrn_R_pos_stac3' or xp_decorative(dp)): continue
        found.append((p,run,shape,target))
    require(len(found)<=1,'Multiple verified body logos; review required')
    return found[0] if found else None

def relocate_logo(doc,parts, *, source=False):
    found=cover_logo(doc,parts,source=source)
    if found is None: return 0,{}
    p,run,shape,target=found
    sect=one(xp(doc,'.//w:sectPr'),'Logo relocation requires one section')
    require(len(xp(sect,'./w:titlePg[not(@w:val="0" or @w:val="false" or @w:val="off")]'))==1,'Distinct first page not enabled')
    refs=xp(sect,'./w:footerReference')
    rid=one([x.get(q('r','id')) for x in refs if x.get(w('type'))=='first'],'First footer missing')
    require(sum(x.get(q('r','id'))==rid for x in refs)==1,'First footer reused')
    docrels=parse(parts[relpath(DOC)])
    footer=target_path(DOC,relationship(docrels,rid),FOOTER_REL)
    require(footer in parts,'Missing first footer')
    require(sum(1 for r in docrels if r.get('Type') == FOOTER_REL and
                target_path(DOC, r, FOOTER_REL) == footer) == 1,
            'First footer shared by another relationship')
    f=parse(parts[footer]); require(f.tag==w('ftr'),'Invalid footer part')
    require(not xp(f,'.//w:drawing | .//w:pict | .//w:tbl | .//w:fldChar | .//w:object'),'First footer not an uncomplicated text footer')
    fp=one([x for x in f.findall(w('p')) if 'SAP UCC Magdeburg' in ''.join(xp(x,'.//w:t/text()'))],'Expected copyright paragraph missing')
    frp=relpath(footer)
    types = parse(parts['[Content_Types].xml'])
    require(any(E.QName(n).localname == 'Default' and n.get('Extension') == 'rels'
                and n.get('ContentType') == 'application/vnd.openxmlformats-package.relationships+xml'
                for n in types), 'Missing relationship content type')
    rels=parse(parts[frp]) if frp in parts else E.Element('{'+PKG+'}Relationships',nsmap={None:PKG})
    require(rels.tag == '{'+PKG+'}Relationships' and all(r.tag == '{'+PKG+'}Relationship' for r in rels),
            'Invalid footer relationship part')
    existing=[r.get('Id') for r in rels]
    require(all(existing) and len(existing)==len(set(existing)),'Invalid or duplicate footer relationship IDs')
    ridnew=next('rId'+str(i) for i in range(1,len(existing)+2) if 'rId'+str(i) not in existing)
    E.SubElement(rels,'{'+PKG+'}Relationship',Id=ridnew,Type=IMAGE_REL,Target=posixpath.relpath(target,posixpath.dirname(footer)))
    # Accept only the supported image drawing children. Do not discard unknown
    # extensions or non-positioning children from the original.
    allowed = [q('wp', n) for n in ('extent','effectExtent','docPr','cNvGraphicFramePr')]
    visual = [n for n in allowed if shape.find(n) is not None] + [q('a','graphic')]
    if shape.tag == q('wp','anchor'):
        # The described Story logo has zero-valued Word 2010 relative sizes;
        # these are positioning metadata, not visual content.
        wp14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing'
        tags = [q('wp', n) for n in ('simplePos','positionH','positionV')]
        tags += [n for n in allowed[:2] if shape.find(n) is not None]
        tags += [q('wp','wrapNone')] + [n for n in allowed[2:] if shape.find(n) is not None] + [q('a','graphic')]
        children = list(shape)
        require([n.tag for n in children[:len(tags)]] == tags,
                'Unexpected logo anchor children')
        extra = children[len(tags):]
        require(not extra or ([n.tag for n in extra] == [f'{{{wp14}}}sizeRelH', f'{{{wp14}}}sizeRelV']
                and all(n.attrib == {'relativeFrom':'page'} and len(n) == 1
                        and n[0].tag == f'{{{wp14}}}{name}' and n[0].text == '0'
                        and not n[0].attrib and not len(n[0])
                        for n, name in zip(extra, ('pctWidth','pctHeight')))),
                'Unexpected relative logo sizing')
        require(shape.get('behindDoc') == '0' and shape.get('locked') == '0',
                'Unexpected locked or behind-text logo')
        simple, horizontal, vertical = children[:3]
        wrap = shape.find(q('wp', 'wrapNone'))
        require(not len(simple) and set(simple.attrib) == {'x', 'y'}
                and not len(wrap) and not wrap.attrib
                and all(not (n.text or '').strip() for n in (simple, horizontal, vertical, wrap))
                and all(set(n.attrib) == {'relativeFrom'} and len(n) == 1
                        and not len(n[0]) and not n[0].attrib
                        and n[0].tag == q('wp', 'posOffset')
                        and re.fullmatch(r'-?\d+', n[0].text or '')
                        for n in (horizontal, vertical)), 'Unexpected logo positioning payload')
    else:
        require([n.tag for n in shape] == visual, 'Unexpected logo inline children')
    # Preserve drawing's visual payload/alt metadata and extent, change placement only.
    extent=one(xp(shape,'./wp:extent'),'Missing logo extent')
    cx,cy=int(extent.get('cx')),int(extent.get('cy'))
    page=one(xp(sect,'./w:pgSz'),'Missing page size')
    margins=one(xp(sect,'./w:pgMar'),'Missing margins')
    width,height=int(page.get(w('w')))*635,int(page.get(w('h')))*635
    left=int(margins.get(w('left')))*635
    # Explicit preview policy: 0.25 inch clearance below logo. The logo can
    # extend above the bottom margin, so a visual overlap check is mandatory.
    bottom=228600
    require(0<cx<width//3 and 0<cy<height//8,'Unexpected logo dimensions')
    anchor=E.Element(q('wp','anchor'),{'distT':'0','distB':'0','distL':'0','distR':'0','simplePos':'0','relativeHeight':'251660288','behindDoc':'0','locked':'0','layoutInCell':'1','allowOverlap':'0'})
    E.SubElement(anchor,q('wp','simplePos'),x='0',y='0')
    ph=E.SubElement(anchor,q('wp','positionH'),relativeFrom='page'); E.SubElement(ph,q('wp','posOffset')).text=str(left)
    pv=E.SubElement(anchor,q('wp','positionV'),relativeFrom='page'); E.SubElement(pv,q('wp','posOffset')).text=str(height-bottom-cy)
    for tag in ('extent','effectExtent'):
        node=shape.find(q('wp',tag))
        if node is not None: anchor.append(deepcopy(node))
    E.SubElement(anchor,q('wp','wrapNone'))
    for tag in ('docPr','cNvGraphicFramePr'):
        node=shape.find(q('wp',tag))
        if node is not None: anchor.append(deepcopy(node))
    graphic=deepcopy(one(xp(shape,'./a:graphic'),'Missing logo graphic'))
    one(xp(graphic,'.//a:blip'),'Missing logo blip').set(q('r','embed'),ridnew)
    anchor.append(graphic)
    clone=deepcopy(run); drawing=clone.find(w('drawing')); drawing.replace(drawing[0],anchor)
    # Inserting a floating drawing in the existing copyright paragraph does
    # not add a new footer line or change any copyright content.
    fp.insert(1 if fp.find(w('pPr')) is not None else 0,clone)
    previous=p.getprevious(); p.getparent().remove(p)
    # Prior presentation pass explicitly tied a Notes paragraph to its logo.
    # Remove that link only if the logo was immediately before a page boundary.
    following=previous.getnext() if previous is not None else None
    if not source and previous is not None and following is not None and xp(following,'./w:pPr/w:pageBreakBefore[@w:val="1"]'):
        keep=xp(previous,'./w:pPr/w:keepNext[@w:val="1"]')
        if len(keep)==1: keep[0].set(w('val'),'0')
    return 1,{footer:serialize(f),frp:serialize(rels)}



def xp_decorative(dp):
    from .cover_picture import decorative
    return decorative(dp)


def package_parts(package):
    return {name: package.archive.read(name) for name in package.parts}


def same_xml(left, right):
    """Exact element/attribute/text comparison, independent of namespace prefixes."""
    def signature(node):
        return (node.tag, tuple(sorted(node.attrib.items())), node.text,
                tuple((signature(c), c.tail) for c in node))
    try:
        return signature(parse(left)) == signature(parse(right))
    except (ValueError, E.XMLSyntaxError):
        return False
