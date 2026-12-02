"""Static audit of the active task branches; not a test of correct answers."""
import ast,csv,json,sys
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from moslab.grading_v14 import R,CORE_TYPES
from moslab.grading_v14_2 import TARGETS
from moslab.strict_rubrics import ADDONS
from moslab.grading_v15_1 import STYLE_SETS,ASSETS,WIDTHS
from moslab.wrap_v15 import TARGETS as WRAPS

def branches(file,func,var,value):
    tree=ast.parse((ROOT/'moslab'/file).read_text());f=next(x for x in tree.body if isinstance(x,ast.FunctionDef) and x.name==func)
    hits=[]
    for node in ast.walk(f):
        if not isinstance(node,ast.If):continue
        names={x.id for x in ast.walk(node.test) if isinstance(x,ast.Name)}
        if names!={var}:continue
        try:matches=eval(compile(ast.Expression(node.test),'<audit>','eval'),{'__builtins__':{}},{var:value})
        except Exception:continue
        if not matches:continue
        for stmt in node.body:
            for call in ast.walk(stmt):
                if isinstance(call,ast.Call) and isinstance(call.func,ast.Name) and call.func.id in ('maybe','review','unsure','unknown','_gold_compare'):
                    arg=call.args[-1] if call.func.id=='_gold_compare' else call.args[0] if call.args else None
                    if isinstance(arg,ast.Constant):msg=str(arg.value)
                    else:msg=ast.unparse(arg) if arg else 'Điều kiện chưa đủ bằng chứng.'
                    hits.append(f'{file}:{call.lineno}: {msg}')
    return list(dict.fromkeys(hits))

custom={
'W365_B1_P1_T1':('header Integral','Mẫu đúng theo tên/cấu trúc mẫu Office hoặc đặc trưng ảnh minh chứng. Nếu cấu trúc Word khác cả hai, vẫn REVIEW.'),
'W365_B1_P5_T5':('resolve đúng comment',''),
'W365_B2_P4_T4':('Intense Emphasis đoạn dưới ảnh',''),
'W365_B2_P4_T1':('Box page border',''),
'W365_B3_P2_T3':('star8 position and size',''),
'W365_B3_P2_T4':('star8 text',''),
'W365_B3_P5_T6':('Facet Even Page','Thiếu mẫu chính xác Facet (Even Page) từ Office.'),
'W365_B2_P1_T1':('Memo.txt',''), 'W365_B2_P2_T1':('MeetingPlan.dotx',''),
'W365_B3_P5_T3':('SmartArt order',''), 'W365_B3_P5_T5':('Banded cover','Thiếu mẫu Banded từ Office.'),
'W365_B3_P6_T6':('WordArt title',''), 'W365_B3_P3_T4':('picture style','Relaxed Perspective, White: chưa có tệp chuẩn Office thật.'),
'X365_B3_P6_T2':('delete Event column J',''),
'X365_B2_P4_T3':('Vacation source defect','Đề nguồn thiếu Package Code và ID; không thể chấm công thức đúng.')}
for id,n in STYLE_SETS.items():custom[id]=('Style Set '+n,'Không tạo/đọc được mẫu Style Set từ Office hoặc các thuộc tính không đủ phân biệt.')
for id,n in ASSETS.items():custom[id]=('asset '+n[1],'Thiếu tài nguyên hỗ trợ gốc.')
for id,n in WIDTHS.items():custom[id]=('column width '+str(n),'')
for id,n in WRAPS.items():custom[id]=('target wrap '+n[2],'Không xác định duy nhất ảnh hoặc không đọc được thuộc tính Wrap Text.')
cat=json.loads((ROOT/'moslab/catalog.json').read_text())
rows=[]
for pack in cat['packs']:
 for p in pack['projects']:
  for t in p['tasks']:
   id=t['id'];word=id.startswith('W');msg=[]
   if id in custom:
    rule,issue=custom[id];route='grading_v15_1 / wrap_v15';msg=[issue] if issue else []
   elif id in TARGETS:
    rule=TARGETS[id];route='grading_v14_2';msg=branches(route+'.py','_word' if word else '_excel','kind',rule)
   elif id in ADDONS:
    rule=ADDONS[id];route='strict_rubrics';msg=branches(route+'.py','word_check' if word else 'xls_check','kind',rule)
   else:
    rule=R[id][0];route='office_checks' if rule in CORE_TYPES else 'grading_v14'
    if rule=='core_property':msg=['Không đọc được thuộc tính Core Property.']
    else:msg=branches(route+'.py',('docx_check' if word else 'excel_check') if route=='office_checks' else ('word_extra' if word else 'excel_extra'),'typ',rule)
   rows.append({'Task ID':id,'Câu hỏi':t['vi'],'Quy tắc đang dùng':rule,'Module':route,'Có nhánh REVIEW riêng tìm thấy':'Có' if msg else 'Không tìm thấy','Điều kiện có thể REVIEW (rà mã tĩnh)':' | '.join(msg),'Ghi chú':'Chưa nghiệm thu Office thật; mọi Task vẫn có thể ERROR nếu file lỗi hoặc REVIEW nếu đề đã có sẵn đáp án.'})
out=ROOT/'RA_SOAT_NHANH_REVIEW_188_TASK_V15_2.csv'
with out.open('w',newline='',encoding='utf-8-sig') as f:
 w=csv.DictWriter(f,fieldnames=rows[0].keys());w.writeheader();w.writerows(rows)
print('Static branch review:',len(rows),'tasks,',sum(r['Có nhánh REVIEW riêng tìm thấy']=='Có' for r in rows),'task-specific potential review branches (not observed runtime failures).')
