"""Evidence-based Integral fallback for W365_B1_P1_T1.

The instructor's four screenshots show a wide, orange bar with a right-aligned
Document Title and no other header content. The starter theme uses Accent 2
D55816. The screenshots are not a saved Office-generated DOCX. This semantic
fallback verifies the observed structural features, not the name alone.
"""
from pathlib import Path
import os,re
from .office_checks import N,q,xml


def quickstyle_paths(name):
    stem=re.sub(r'[^a-z0-9]','',name.casefold())
    if os.name!='nt':return []
    paths=[]
    for key in ('ProgramFiles','ProgramFiles(x86)'):
        base=Path(os.environ.get(key,'C:/Program Files'))/'Microsoft Office'
        for pattern in ('root/Office*/*/QuickStyles/*.dotx','Office*/*/QuickStyles/*.dotx'):
            paths.extend(p for p in base.glob(pattern) if re.sub(r'[^a-z0-9]','',p.stem.casefold())==stem)
    return list(dict.fromkeys(paths))


def integral_layout(root,z,sect):
    # Scope: default header only. Caller separately checks header relationships,
    # Different First Page, and empty first-page header.
    # A named content control (Title/Document Title), document title field,
    # or Word's standard title placeholder must be present.
    text=' '.join(root.xpath('.//w:t/text()',namespaces=N)).strip()
    aliases=root.xpath('.//w:sdtPr/w:alias/@w:val | .//w:sdtPr/w:tag/@w:val',namespaces=N)
    fields=' '.join(root.xpath('.//w:instrText/text() | .//w:fldSimple/@w:instr',namespaces=N))
    bindings=root.xpath('.//w:sdtPr/w:dataBinding/@w:xpath',namespaces=N)
    named=any(re.sub(r'[^a-z]','',a.casefold()) in {'title','documenttitle'} for a in aliases)
    title_control=named or any(re.search(r'(?i)(?:^|[:/])title(?:\[|/|$)',a) for a in bindings) or bool(re.search(r'\b(?:DOCPROPERTY\s+)?TITLE\b',fields,re.I))
    placeholder=re.sub(r'\s+',' ',text).casefold()=='[document title]'
    if not (title_control or placeholder):return False
    if any(re.search(r'author|page number|date|company',a,re.I) for a in aliases) or re.search(r'\b(?:AUTHOR|PAGE|NUMPAGES|DATE)\b',fields,re.I):return False
    # If a real title control exists, it may contain a filled document title.
    if title_control:
        outside=root.xpath('.//w:t[not(ancestor::w:sdt)]/text()',namespaces=N)
        if ''.join(outside).strip() and not placeholder and not fields:return False
    # Word's Accent 2 resolves from the actual file, not the faded view colour.
    try:
        theme=xml(z,'word/theme/theme1.xml')
        rgb=theme.xpath('//*[local-name()="clrScheme"]/*[local-name()="accent2"]/*/@val')
    except (KeyError,ValueError):rgb=[]
    colors={'D55816'}|{x.upper() for x in rgb if re.fullmatch(r'[0-9a-fA-F]{6}',x)}
    def shaded(node):
        for sh in node.xpath('.//w:shd',namespaces=N):
            if sh.get(q('w','themeFill'))=='accent2' or sh.get(q('w','fill'),'').upper() in colors:return True
        # DrawingML rectangle fill or VML shape fill (if Word serializes the bar as a shape).
        for sh in node.xpath('.//*[local-name()="solidFill"]/*[local-name()="schemeClr" or local-name()="srgbClr"]'):
            if sh.get('val','')=='accent2' or sh.get('val','').upper() in colors:return True
        return any(x.get('fillcolor','').lstrip('#').upper() in colors for x in node.xpath('.//*[local-name()="shape" or local-name()="rect"]'))
    def right(node):
        return bool(node.xpath('.//w:jc[@w:val="right"] | .//w:tab[@w:val="right"]',namespaces=N))
    def white(node):
        return bool(node.xpath('.//w:color[@w:val="FFFFFF" or @w:val="ffffff" or @w:themeColor="background1" or @w:themeColor="light1"]',namespaces=N))
    try:
        page=sect.find(q('w','pgSz'));m=sect.find(q('w','pgMar'))
        width=int(page.get(q('w','w')))-int(m.get(q('w','left')))-int(m.get(q('w','right')))
    except (AttributeError,TypeError,ValueError):width=9360
    # Integral is a one-row, wide title band, not a small box or unformatted header.
    tables=root.xpath('.//w:tbl[not(ancestor::w:tbl)]',namespaces=N)
    for table in tables:
        rows=table.xpath('./w:tr',namespaces=N)
        if len(rows)!=1 or not right(table) or not shaded(table) or not white(table):continue
        tw=table.find('./w:tblPr/w:tblW',namespaces=N)
        vals=table.xpath('./w:tblGrid/w:gridCol/@w:w',namespaces=N)
        try:
            wide=(sum(map(int,vals))>=0.85*width if vals else False)
            if tw is not None:
                typ=tw.get(q('w','type'));v=int(tw.get(q('w','w'),'0'))
                wide=wide or (typ=='pct' and v>=4250) or (typ=='dxa' and v>=0.85*width)
        except ValueError:continue
        if wide:return True
    # The band may instead be represented by a wide rectangular drawing.
    for shape in root.xpath('.//*[local-name()="anchor" or local-name()="inline"]'):
        ext=shape.xpath('./*[local-name()="extent"]/@cx')
        if not ext:continue
        try:wide=int(ext[0])>=0.85*width*635
        except ValueError:continue
        if wide and shaded(shape) and right(shape) and white(shape):return True
    return False
