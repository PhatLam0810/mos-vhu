"""Regression fixtures for V15.1. XML fixtures, NOT Word 365-generated answers."""
import sys,json,tempfile,shutil,io
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from moslab.grade import grade_task
from moslab.grading_v15_1 import W15,style_signature,compare_style,prepare_additional
from moslab.office_checks import q,N,xml
from moslab.wrap_v15 import prepare_attempt
C=json.loads((ROOT/'moslab/catalog.json').read_text());TASKS={t['id']:(ROOT/p['source'],t) for pack in C['packs'] for p in pack['projects'] for t in p['tasks']}

def patch(src,out,parts):
    with ZipFile(src) as z,ZipFile(out,'w') as o:
        for x in z.infolist():o.writestr(x,parts.pop(x.filename,z.read(x.filename)))
        for n,b in parts.items():o.writestr(n,b)
def data(rt):return E.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)
def status(out,id):b,t=TASKS[id];return grade_task(out,b,t).status

def root_for(id):
    p,t=TASKS[id]
    with ZipFile(p) as z:return p,xml(z,'word/document.xml')

def ptext(p):return ''.join(p.xpath('.//w:t/text()',namespaces=N))

with tempfile.TemporaryDirectory() as td:
    td=Path(td)
    # Resolve uses the comment's paragraph ID, not a count or existence.
    id='W365_B1_P5_T5';base,t=TASKS[id];dst=td/'comment.docx'
    with ZipFile(base) as z:ext=xml(z,'word/commentsExtended.xml')
    ext[0].set('{'+W15+'}done','1');patch(base,dst,{'word/commentsExtended.xml':data(ext)});assert status(dst,id)=='PASS'
    ext[0].set('{'+W15+'}done','0');patch(base,dst,{'word/commentsExtended.xml':data(ext)});assert status(dst,id)=='FAIL'
    ext[0].set('{'+W15+'}done','1');ext[0].set('{'+W15+'}paraId','00000000');patch(base,dst,{'word/commentsExtended.xml':data(ext)});assert status(dst,id)=='FAIL'
    print('Resolve: correct, unresolved, unrelated comment = PASS/FAIL/FAIL')
    # Integral: relationships to default header, correct block name, first page empty.
    id='W365_B1_P1_T1';base,root=root_for(id);dst=td/'header.docx'
    with ZipFile(base) as z:rels=xml(z,'word/_rels/document.xml.rels');types=xml(z,'[Content_Types].xml')
    sect=root.xpath('.//w:sectPr',namespaces=N)[0];h=E.Element(q('w','headerReference'));h.set(q('w','type'),'default');h.set(q('r','id'),'rIdQA999');sect.insert(0,h);E.SubElement(sect,q('w','titlePg'))
    E.SubElement(rels,'{'+N['rel']+'}Relationship',Id='rIdQA999',Type=N['r']+'/header',Target='headerQA.xml')
    E.SubElement(types,'{http://schemas.openxmlformats.org/package/2006/content-types}Override',PartName='/word/headerQA.xml',ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')
    hdr=E.Element(q('w','hdr'),nsmap={'w':N['w']});s=E.SubElement(hdr,q('w','sdt'));pr=E.SubElement(s,q('w','sdtPr'));alias=E.SubElement(pr,q('w','alias'));alias.set(q('w','val'),'Integral');c=E.SubElement(s,q('w','sdtContent'));p=E.SubElement(c,q('w','p'));r=E.SubElement(p,q('w','r'));E.SubElement(r,q('w','t')).text='Test Header'
    def header_file():patch(base,dst,{'word/document.xml':data(root),'word/_rels/document.xml.rels':data(rels),'word/headerQA.xml':data(hdr),'[Content_Types].xml':data(types)})
    header_file();assert status(dst,id)=='PASS';sect.find(q('w','titlePg')).set(q('w','val'),'0');header_file();assert status(dst,id)=='FAIL';sect.find(q('w','titlePg')).set(q('w','val'),'1');alias.set(q('w','val'),'Other');header_file();assert status(dst,id)!='PASS'
    print('Integral metadata fixture: named header + first-page exclusion accepted; flag off or wrong name not accepted')
    # Map: genuine source image, wrong location and recompressed image.
    id='W365_B1_P4_T5';base,t=TASKS[id];from docx import Document
    from docx.shared import Inches
    from PIL import Image
    asset=ROOT/'support/W365_B1/map.jpg';dst=td/'map.docx'
    def picture(target,img):
        d=Document(base);d.paragraphs[target].add_run().add_picture(str(img),width=Inches(3));d.save(dst)
    picture(9,asset);assert status(dst,id)=='PASS';picture(7,asset);assert status(dst,id)=='FAIL'
    other=td/'different.jpg';Image.new('RGB',(200,200),'black').save(other);picture(9,other);assert status(dst,id)=='FAIL'
    recoded=td/'recoded.jpg';Image.open(asset).convert('RGB').save(recoded,quality=87);picture(9,recoded);assert status(dst,id)=='PASS'
    print('Map: correct source, wrong location, wrong image, re-encoded image = PASS/FAIL/FAIL/PASS')
    # Style set comparator tests only: actual style-set reference is Windows COM.
    old={'Normal/rPr/sz':(('val','22'),),'Title/pPr/jc':(('val','left'),),'Heading1/pPr/spacing':(('after','100'),)}
    ref={'Normal/rPr/sz':(('val','24'),),'Title/pPr/jc':(('val','center'),),'Heading1/pPr/spacing':(('after','120'),)}
    assert compare_style(ref,old,ref,'Centered').status=='PASS';assert compare_style(old,old,ref,'Centered').status=='FAIL'
    wrong=dict(ref);wrong['Title/pPr/jc']=(('val','left'),);assert compare_style(wrong,old,ref,'Centered').status=='FAIL';assert compare_style(ref,old,None,'Centered').status=='REVIEW'
    print('Style comparison: exact, unchanged, wrong preset, missing reference = PASS/FAIL/FAIL/REVIEW')
    # Baseline fixes: two originally pre-solved tasks reset in attempt only.
    for id in ('W365_B2_P4_T1','X365_B1_P4_T4'):
        base,t=TASKS[id];dst=td/base.name;shutil.copy2(base,dst);prepare_additional(dst,id.rsplit('_T',1)[0]);assert status(dst,id)=='FAIL';shutil.copy2(base,dst);assert status(dst,id)=='PASS'
    print('Pre-solved border and table-style tasks reset; desired final property accepted.')
print('V15.1 core fixture tests passed.')
