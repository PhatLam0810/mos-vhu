"""Target-specific wrapping, including a corrected attempt starter for P1/T6."""
from zipfile import ZipFile
from pathlib import Path
from lxml import etree as E
import hashlib, posixpath, os, tempfile
from .grade import result, review
WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PIC='http://schemas.openxmlformats.org/drawingml/2006/picture'
NS={'wp':WP,'w':W,'a':A,'pic':PIC}
TARGETS={'W365_B1_P1_T6':('1978189354','Picture 7','wrapTight'),
         'W365_B1_P5_T4':('1294915790','Picture 2','wrapSquare')}

def pictures(z,root):
    rels=E.fromstring(z.read('word/_rels/document.xml.rels'))
    links={r.get('Id'):r.get('Target') for r in rels if r.get('TargetMode')!='External'}
    found=[]
    for node in root.xpath('//wp:anchor | //wp:inline',namespaces=NS):
        if not node.xpath('.//pic:pic',namespaces=NS):continue
        pr=node.find(f'{{{WP}}}docPr')
        if pr is None:continue
        hashes=[]
        for blip in node.xpath('.//pic:pic//a:blip',namespaces=NS):
            target=links.get(blip.get(f'{{{REL}}}embed'))
            if target:
                name=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('word',target))
                if name in z.namelist():hashes.append(hashlib.sha256(z.read(name)).hexdigest())
        found.append((node,pr.get('id'),pr.get('name'),set(hashes)))
    return found

def mode(node):
    if E.QName(node).localname=='inline':return 'inline'
    modes=[E.QName(x).localname for x in node if E.QName(x).namespace==WP and E.QName(x).localname.startswith('wrap')]
    return modes[0] if len(modes)==1 else None

def check(path,starter,identity):
    if identity not in TARGETS:return None
    pid,name,wanted=TARGETS[identity]
    with ZipFile(starter) as b,ZipFile(path) as z:
        base=pictures(b,E.fromstring(b.read('word/document.xml')))
        ref=[x for x in base if x[1]==pid and x[2]==name]
        if len(ref)!=1:return review('Không xác định được ảnh mục tiêu trong đề gốc.','Target picture in starter is ambiguous.')
        items=pictures(z,E.fromstring(z.read('word/document.xml')))
        exact=[x for x in items if x[3]&ref[0][3]]
        if len(exact)!=1:
            exact=[x for x in (exact or items) if x[1]==pid and x[2]==name]
        if len(exact)!=1:return review('Không xác định duy nhất hình ảnh cần kiểm tra.','Cannot identify the unique target picture.')
        actual=mode(exact[0][0]);label=wanted[4:]
        if actual is None:return review('Không đọc được kiểu Wrap Text của ảnh mục tiêu.','Target picture wrapping cannot be determined.')
        return result(actual==wanted,f'Ảnh mục tiêu: {actual.removeprefix("wrap")}; yêu cầu {label}.',f'Target picture: {actual.removeprefix("wrap")}; expected {label}.',label,actual.removeprefix('wrap'))

def prepare_attempt(path,project_id):
    """The supplied P1 master already has the solution. Reset ONLY its target in the working copy."""
    if project_id!='W365_B1_P1':return
    path=Path(path);fd,tmp=tempfile.mkstemp(dir=path.parent,suffix='.docx');os.close(fd)
    try:
        with ZipFile(path) as z:
            root=E.fromstring(z.read('word/document.xml'))
            matches=[x[0] for x in pictures(z,root) if x[1:3]==('1978189354','Picture 7')]
            if len(matches)!=1 or mode(matches[0])!='wrapTight':raise ValueError('Unexpected P1/T6 starter wrapping')
            node=matches[0];old=node.find(f'{{{WP}}}wrapTight')
            new=E.Element(f'{{{WP}}}wrapSquare',wrapText=old.get('wrapText','bothSides'))
            node.replace(old,new)
            data=E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
            with ZipFile(tmp,'w') as out:
                for info in z.infolist():out.writestr(info,data if info.filename=='word/document.xml' else z.read(info.filename))
        os.replace(tmp,path)
    finally:Path(tmp).unlink(missing_ok=True)
