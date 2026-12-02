"""Verify only each instructor-supplied task; never grade other tasks in those files.
Usage: python qa/KIEM_THU_V15_3.py /path/to/instructor_samples
Negative examples are synthetic mutations, not actual wrong Office answers.
"""
import sys,json,re,tempfile,csv,shutil,hashlib
from pathlib import Path
from collections import Counter
from zipfile import ZipFile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from moslab.grade import grade_task
from moslab.grading_v15_3 import *
from moslab.session_files import digest
from moslab.wrap_v15 import prepare_attempt
from moslab.grading_v15_1 import prepare_additional
CAT=json.loads((ROOT/'moslab/catalog.json').read_text(encoding='utf-8'))
TASKS={t['id']:(ROOT/p['source'],t) for k in CAT['packs'] for p in k['projects'] for t in p['tasks']}
SAMPLES=Path(sys.argv[1]) if len(sys.argv)>1 else ROOT/'QA_GIANG_VIEN'/'DAP_AN_V15_3'
FILES={}
for f in SAMPLES.glob('* – Project *'):
    m=re.fullmatch(r'(Word|Excel) P(\d+) – Project (\d+) – Task (\d+)\.(docx|xlsx)',f.name)
    if m:FILES[('W' if m[1]=='Word' else 'X')+f'365_B{m[2]}_P{m[3]}_T{m[4]}']=f
assert set(FILES)==set(REFERENCES),'Provide the eight instructor samples, named as originally supplied.'

def patch(src,out,part,edit):
    with ZipFile(src) as z:
        r=xml(z,part);edit(r)
        with ZipFile(out,'w') as o:
            for i in z.infolist():o.writestr(i,E.tostring(r,encoding='UTF-8',xml_declaration=True,standalone=True) if i.filename==part else z.read(i.filename))

def replace_part(src,out,part,replacement):
    with ZipFile(src) as z,ZipFile(out,'w') as o:
        for i in z.infolist():o.writestr(i,replacement if i.filename==part else z.read(i.filename))

rows=[];negative=[];bank=[]
with tempfile.TemporaryDirectory() as td:
    td=Path(td)
    for id,f in sorted(FILES.items()):
        base,t=TASKS[id];g=grade_task(f,base,t);old=grade_task(base,base,t)
        assert g.status=='PASS' and old.status=='FAIL',(id,g,old)
        rows.append({'Task ID':id,'File đáp án do giảng viên cung cấp':f.name,'SHA256 đáp án':digest(f),'Câu hỏi':t['vi'],'Kết quả đáp án thật':g.status,'Kết quả đề gốc':old.status,'Chi tiết chấm':g.vi})
        print(id,g.status,old.status,g.vi)
    def wrong(id,label,part=None,edit=None,raw=None):
        f=FILES[id];base,t=TASKS[id];out=td/('wrong'+f.suffix)
        if raw is not None:replace_part(f,out,part,raw)
        else:patch(f,out,part,edit)
        g=grade_task(out,base,t);negative.append({'Task ID':id,'Tình huống sai mô phỏng':label,'Kết quả':g.status,'Chi tiết':g.vi});print('NEG',id,label,g.status)
        assert g.status=='FAIL',(id,label,g)
    def no_first(r):
        for e in r.xpath('.//w:sectPr/w:titlePg',namespaces=N):e.getparent().remove(e)
    wrong('W365_B1_P1_T1','Tắt Different First Page','word/document.xml',no_first)
    wrong('W365_B3_P5_T6','Tắt Different First Page','word/document.xml',no_first)
    for id in STYLE_SETS:
        with ZipFile(TASKS[id][0]) as z:raw=z.read('word/styles.xml')
        wrong(id,'Khôi phục Style Set đề gốc','word/styles.xml',raw=raw)
    def cam(r):r.xpath('.//*[local-name()="camera"]')[0].set('prst','orthographicFront')
    wrong('W365_B3_P3_T4','Đổi camera khác','word/document.xml',cam)
    def title(r):
        for s in r.xpath('.//w:sdt[w:sdtPr/w:alias[@w:val="Title"]]',namespaces=N):
            for n in s.xpath('.//w:t',namespaces=N):
                if 'Gourmet Fudge' in n.text:n.text='Wrong title'
    wrong('W365_B3_P5_T5','Sai Document Title','word/document.xml',title)
    def cover_fill(r):
        n=r.xpath('.//*[local-name()="wsp"]//*[local-name()="solidFill"]/*[local-name()="schemeClr"]')[0];n.set('val','accent4')
    wrong('W365_B3_P5_T5','Đổi màu đặc trưng của Banded','word/document.xml',cover_fill)
    def bad_formula(r):r.xpath('.//x:c[@r="E26"]/x:f',namespaces=N)[0].text='LEFT(B26,2)'
    wrong('X365_B2_P4_T3','LEFT chỉ lấy 2 ký tự','xl/worksheets/sheet1.xml',bad_formula)
    def hardcode(r):
        c=r.xpath('.//x:c[@r="E26"]',namespaces=N)[0];c.remove(c.find(q('x','f')))
    wrong('X365_B2_P4_T3','Nhập kết quả tĩnh, không dùng hàm','xl/worksheets/sheet1.xml',hardcode)
    def wrong_shared(r):r.xpath('.//x:c[@r="E27"]/x:f',namespaces=N)[0].text='LEFT($B$27,3)'
    wrong('X365_B2_P4_T3','Công thức shared cố định sai hàng','xl/worksheets/sheet1.xml',wrong_shared)
    # All 188 untouched working tasks: independent of actual answer samples.
    for pack in CAT['packs']:
        for p in pack['projects']:
            base=ROOT/p['source'];assert digest(base)==CAT['source_sha256'][p['source']]
            out=td/base.name;shutil.copy2(base,out);prepare_attempt(out,p['id']);prepare_additional(out,p['id'])
            for t in p['tasks']:
                g=grade_task(out,base,t);bank.append({'Task ID':t['id'],'Môn':pack['subject'],'Practice':pack['name']['vi'],'Câu hỏi':t['vi'],'Kết quả bản chưa làm':g.status,'Chi tiết':g.vi,'Đã kiểm tra đáp án Office thật riêng Task trong V15.3':'Có' if t['id'] in FILES else 'Chưa'})
            out.unlink()
    counts=Counter(r['Kết quả bản chưa làm'] for r in bank);print('Full bank:',counts);assert len(bank)==188 and counts=={'FAIL':188},counts
for name,data in [('NGHIEM_THU_8_TASK_V15_3.csv',rows),('KIEM_THU_SAI_V15_3.csv',negative),('DOI_CHIEU_188_TASK_V15_3.csv',bank)]:
    with (ROOT/name).open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=data[0].keys());w.writeheader();w.writerows(data)
print('V15.3: 8 real positive samples, 8 starter negatives,',len(negative),'synthetic wrong cases, 188 untouched working tasks.')
