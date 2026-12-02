"""Synthetic XML regression, NOT Office-produced answers."""
import sys,json,tempfile,shutil,csv
from collections import Counter
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from moslab.grade import grade_task
from moslab.office_checks import N,q,xml
from moslab.grading_v15_1 import gallery_matches,prepare_additional
from moslab.wrap_v15 import prepare_attempt
from moslab.session_files import digest
C=json.loads((ROOT/'moslab/catalog.json').read_text());TASKS={t['id']:(ROOT/p['source'],t) for pack in C['packs'] for p in pack['projects'] for t in p['tasks']}
assert gallery_matches('hdr','header') and gallery_matches('coverPg','cover') and not gallery_matches('ftr','header')
def data(rt):return E.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)
def patch(src,out,parts):
    with ZipFile(src) as z,ZipFile(out,'w') as o:
        for x in z.infolist():o.writestr(x,parts.pop(x.filename,z.read(x.filename)))
        for n,b in parts.items():o.writestr(n,b)
def sub(node,name,**kw):
    el=E.SubElement(node,q('w',name));[el.set(q('w',k),str(v)) for k,v in kw.items()];return el

def fixture(base,out,flag=True,fill='D55816',align='right',wide=True,author=False,first=False,header=True):
    with ZipFile(base) as z:rt=xml(z,'word/document.xml');rels=xml(z,'word/_rels/document.xml.rels');types=xml(z,'[Content_Types].xml')
    sect=rt.xpath('.//w:sectPr',namespaces=N)[0]
    if flag:sub(sect,'titlePg')
    def bind(kind,part,id):
        h=E.Element(q('w','headerReference'));h.set(q('w','type'),kind);h.set(q('r','id'),id);sect.insert(0,h)
        E.SubElement(rels,'{'+N['rel']+'}Relationship',Id=id,Type=N['r']+'/header',Target=part)
        E.SubElement(types,'{http://schemas.openxmlformats.org/package/2006/content-types}Override',PartName='/word/'+part,ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')
    parts={}
    if header:
        bind('default','headerQA.xml','rIdQA99')
        hdr=E.Element(q('w','hdr'),nsmap={'w':N['w']});t=sub(hdr,'tbl');tp=sub(t,'tblPr');sub(tp,'tblW',type='dxa',w=9360 if wide else 1600);g=sub(t,'tblGrid');sub(g,'gridCol',w=9360 if wide else 1600)
        cell=sub(sub(t,'tr'),'tc');sub(sub(cell,'tcPr'),'shd',val='clear',fill=fill);p=sub(cell,'p');sub(sub(p,'pPr'),'jc',val=align)
        s=sub(p,'sdt');sub(sub(s,'sdtPr'),'alias',val='Title');r=sub(sub(s,'sdtContent'),'r');sub(sub(r,'rPr'),'color',val='FFFFFF');sub(r,'t').text='[DOCUMENT TITLE]'
        if author:
            s=sub(p,'sdt');sub(sub(s,'sdtPr'),'alias',val='Author');sub(sub(sub(s,'sdtContent'),'r'),'t').text='Author'
        sub(hdr,'p');parts['word/headerQA.xml']=data(hdr)
    if first:
        bind('first','headerFirstQA.xml','rIdQA98');hdr=E.Element(q('w','hdr'));sub(sub(sub(hdr,'p'),'r'),'t').text='Visible first header';parts['word/headerFirstQA.xml']=data(hdr)
    parts.update({'word/document.xml':data(rt),'word/_rels/document.xml.rels':data(rels),'[Content_Types].xml':data(types)})
    patch(base,out,parts)

with tempfile.TemporaryDirectory() as td:
    td=Path(td);base,t=TASKS['W365_B1_P1_T1'];out=td/'header.docx'
    cases=[('Integral layout, no Integral name',{},'PASS'),('first page setting off',{'flag':False},'FAIL'),('nonempty first header',{'first':True},'FAIL'),('no default header',{'header':False},'FAIL'),('wrong colour',{'fill':'0000FF'},'REVIEW'),('left alignment',{'align':'left'},'REVIEW'),('narrow bar',{'wide':False},'REVIEW'),('additional author field',{'author':True},'REVIEW')]
    for name,opts,want in cases:
        fixture(base,out,**opts);actual=grade_task(out,base,t).status;assert actual==want,(name,actual,want);print(name,actual)
    rows=[]
    from moslab.grading_v14 import R
    from moslab.grading_v14_2 import TARGETS
    for pack in C['packs']:
        for p in pack['projects']:
            base=ROOT/p['source'];assert digest(base)==C['source_sha256'][p['source']];out=td/base.name;shutil.copy2(base,out);prepare_attempt(out,p['id']);prepare_additional(out,p['id'])
            for t in p['tasks']:
                x=grade_task(out,base,t)
                rows.append({'Task ID':t['id'],'Môn':pack['subject'],'Practice':pack['name'],'Câu hỏi':t['vi'],'Có tiêu chí': 'Có' if t['id'] in R or t['id'] in TARGETS else 'Không','Quy tắc nguồn':str(R.get(t['id'],TARGETS.get(t['id']))),'Kết quả đề chưa làm':x.status,'Chi tiết':x.vi,'Nghiệm thu đáp án Office thật':'Chưa'})
            out.unlink()
    assert len(rows)==188 and all(r['Có tiêu chí']=='Có' for r in rows)
    counts=Counter(r['Kết quả đề chưa làm'] for r in rows);print('Full bank:',counts);assert counts=={'FAIL':187,'REVIEW':1},counts
    with (ROOT/'DOI_CHIEU_188_TASK_V15_2.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=rows[0].keys());w.writeheader();w.writerows(rows)
print('V15.2 regression tests completed.')
