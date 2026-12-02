from pathlib import Path
from zipfile import ZipFile
from lxml import etree
import json, sys, re
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from moslab.grade import grade_task
from moslab.office_checks import N,q
CAT=json.loads((ROOT/'moslab'/'catalog.json').read_text())
IDX={t['id']:(t,ROOT/pr['source']) for pk in CAT['packs'] for pr in pk['projects'] for t in pr['tasks']}
OUT=Path(__file__).parent/'fixtures_new';OUT.mkdir(exist_ok=True)

def patch(src,dst,fn):
 with ZipFile(src) as z,ZipFile(dst,'w') as out:
  for x in z.infolist():
   data=z.read(x.filename)
   if x.filename == 'word/document.xml' or x.filename.startswith('xl/worksheets/sheet') and x.filename.endswith('.xml'):
    data=fn(x.filename,data)
   out.writestr(x,data)
 return dst

TID='W365_B1_P1_T2';t,src=IDX[TID]

def edit_wsym(file,data,code='F0E1',font='Webdings',after=False):
 if file!='word/document.xml':return data
 rt=etree.fromstring(data)
 pars=[p for p in rt.xpath('.//w:body/w:p',namespaces=N) if 'Caution: the baking' in ''.join(p.xpath('.//w:t/text()',namespaces=N))]
 assert len(pars)==1
 p=pars[0];run=etree.Element(q('w','r'))
 rpr=etree.SubElement(run,q('w','rPr'));fonts=etree.SubElement(rpr,q('w','rFonts'))
 fonts.set(q('w','ascii'),font);fonts.set(q('w','hAnsi'),font)
 sym=etree.SubElement(run,q('w','sym'));sym.set(q('w','font'),font);sym.set(q('w','char'),code)
 anchor=next(r for r in p.xpath('./w:r',namespaces=N) if 'Caution:' in ''.join(r.xpath('.//w:t/text()',namespaces=N)))
 p.insert(p.index(anchor)+(1 if after else 0),run)
 return etree.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)

CASES=[('W1P1T2_correct',lambda f,b:edit_wsym(f,b,'F0E1','Webdings',False),'PASS'),
 ('W1P1T2_wrong_font',lambda f,b:edit_wsym(f,b,'F0E1','Wingdings',False),'FAIL'),
 ('W1P1T2_wrong_code',lambda f,b:edit_wsym(f,b,'F0E2','Webdings',False),'FAIL'),
 ('W1P1T2_wrong_position',lambda f,b:edit_wsym(f,b,'F0E1','Webdings',True),'FAIL')]
for name,fn,wanted in CASES:
 test=patch(src,OUT/(name+'.docx'),fn)
 g=grade_task(test,src,t)
 print(name,g.status,wanted)
 assert g.status==wanted,(name,g.status,g.vi)

def patch_xstyles(filepath,data):
 if not filepath.endswith('sheet2.xml'):return data
 rt=etree.fromstring(data)
 # Validate Programs actually is the second sheet in this workbook
 for cell_id,style in [('A1','32'),('A2','33')]:
  x=rt.xpath('.//x:sheetData/x:row/x:c[@r=$addr]',namespaces=N,addr=cell_id)
  assert len(x)==1
  x[0].set('s',style)
 return etree.tostring(rt,encoding='utf-8',xml_declaration=True,standalone=True)

TID='X365_B1_P2_T1';t,src=IDX[TID]
# Locate actual sheet relationship for Programs to avoid trusting physical sheet2 path.
from moslab.office_checks import ExcelBook
book=ExcelBook(src);target_path=book.sheet('Programs')[1];book.close()

def e_format(path,data):
 if path!=target_path:return data
 rt=etree.fromstring(data)
 for cell_id,style in [('A1','32'),('A2','33')]:
  c=rt.xpath('.//x:c[@r=$ref]',namespaces=N,ref=cell_id)
  assert len(c)==1
  c[0].set('s',style)
 return etree.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)

p=patch(src,OUT/(TID+'.xlsx'),e_format)
g=grade_task(p,src,t)
print(TID,g.status)
assert g.status=='PASS',g.vi

# Replace version of grade_task after a synthetic wrong attempt (same file, no edits)
g=grade_task(src,src,t);assert g.status!='PASS'

print('PASS: 4 Word symbol scenarios, 1 Excel copy-format PASS, unedited baseline rejected')

# Strongly scoped Word TOC task: actual field switches, not literal text content.
TID='W365_B1_P5_T3';t,src=IDX[TID]
def toc_fix(file,data):
 if file!='word/document.xml':return data
 return data.replace(b'TOC \\o "1-3"',b'TOC \\o "1-1"')
p=patch(src,OUT/(TID+'.docx'),toc_fix)
assert grade_task(p,src,t).status=='PASS'

# Two-key Word table sort: preserve exact table rows and sort by Period, Dinosaur.
TID='W365_B2_P5_T3';t,src=IDX[TID]
def dinosaur_sort(file,data):
 if file!='word/document.xml':return data
 rt=etree.fromstring(data);tbl=rt.xpath('.//w:tbl',namespaces=N)[0]
 rows=tbl.xpath('./w:tr',namespaces=N)
 def key(tr):
  c=tr.xpath('./w:tc',namespaces=N)
  return tuple(''.join(cell.xpath('.//w:t/text()',namespaces=N)).casefold() for cell in c[::-1])
 ordered=sorted(rows[1:],key=key)
 # Same nodes, only reorder physical rows
 for rr in rows[1:]:tbl.remove(rr)
 for rr in ordered:tbl.append(rr)
 return etree.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)
p=patch(src,OUT/(TID+'.docx'),dinosaur_sort)
assert grade_task(p,src,t).status=='PASS',grade_task(p,src,t).vi

# Table sorting with all ORIGINAL row data intact; remap cell addresses exactly.
# Not a golden Office output, merely a synthetic checker regression test.
import copy
from moslab.strict_rubrics import table_header_and_rows

def xsort_edit(source_id,sheet,key_function):
 t,src=IDX[source_id]
 b=ExcelBook(src)
 spath=b.sheet(sheet)[1]
 obj=table_header_and_rows(b,sheet)
 tbl=b.tables(sheet)[0]
 ref=tbl.get('ref');begin=int(re.search(r'\d+',ref.split(':')[0]).group())
 n=len(obj)-1
 # Exclude last GRAND TOTAL row from sort for Income
 if sheet=='Income' and source_id.endswith('_P7_T2'):
  sortable=list(range(1,n))
 else:
  sortable=list(range(1,n+1))
 mapping=sorted(sortable,key=lambda k:key_function(obj[k],obj[0]))
 b.close()
 def action(file,data):
  if file!=spath:return data
  rt=etree.fromstring(data)
  sheetdata=rt.xpath('./x:sheetData',namespaces=N)[0]
  old_rows={int(r.get('r')):r for r in sheetdata.xpath('./x:row',namespaces=N)}
  # Rewrite only affected target row slots; keep other rows untouched.
  for target_idx,old_idx in enumerate(mapping,1):
   target_row=begin+target_idx;old_row=begin+old_idx
   row=copy.deepcopy(old_rows[old_row]);row.set('r',str(target_row))
   for c in row.xpath('./x:c',namespaces=N):
    old_addr=c.get('r','');c.set('r',re.sub(r'\d+$',str(target_row),old_addr))
   previous=old_rows[target_row]
   sheetdata.replace(previous,row)
  return etree.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)
 result_file=patch(src,OUT/(source_id+'.xlsx'),action)
 return grade_task(result_file,src,t)

TID='X365_B1_P3_T3';res=xsort_edit(TID,'NY City',lambda row,headers:(row[headers.index('Country')].casefold(),row[headers.index('City')].casefold()))
print(TID,res.status);assert res.status=='PASS',res.vi

TID='X365_B3_P7_T2'
def custom_key(row,header):
 d=dict(zip(header,row));name=d['Menu Item'].casefold()
 priority=(0,'') if name=='taco meal' else (1,'') if name=='riblet meal' else (2,name)
 return (priority,d['Location'].casefold(),-float(d['Total']))
res=xsort_edit(TID,'Income',custom_key)
print(TID,res.status);assert res.status=='PASS',res.vi

print('PASS: Word TOC, two-key Word sort, two-key Excel sort, custom Excel sort')
