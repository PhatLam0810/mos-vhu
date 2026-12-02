"""V14: validate *real* Word/Excel 365 saved artifacts against source rubrics.

Each file represents ONE task solved on a new original starter. The file name must
be the task ID plus its document suffix, e.g. X365_B3_P3_T3.xlsx.
Files in BAI_LAM_DUNG and BAI_LAM_SAI are expected-good and expected-bad examples.
Do not mistake a synthetic-XML fixture for an Office-created artifact.
"""
from pathlib import Path
import json, csv, sys, datetime
from collections import Counter
from moslab.grade import grade_task
from moslab.grading_v14 import R
from moslab.session_files import digest

ROOT=Path(__file__).resolve().parent
CAT=json.loads((ROOT/'moslab'/'catalog.json').read_text(encoding='utf-8'))
INDEX={t['id']:(ROOT/project['source'],t,project['id']) for pack in CAT['packs'] for project in pack['projects'] for t in project['tasks']}
CORRECT=ROOT/'BAI_LAM_DUNG'; INCORRECT=ROOT/'BAI_LAM_SAI'
CORRECT.mkdir(exist_ok=True); INCORRECT.mkdir(exist_ok=True)
rows=[]
for task_id,(original,task,project_id) in sorted(INDEX.items()):
    ext=original.suffix
    good=CORRECT/(task_id+ext)
    bad=INCORRECT/(task_id+ext)
    record={'task_id':task_id,'project':project_id,'question_vi':task['vi'],
            'has_provisional_rule':task_id in R,'expected_correct':'PASS',
            'correct_file':'', 'correct_status':'MISSING',
            'expected_incorrect':'FAIL', 'incorrect_file':'','incorrect_status':'MISSING',
            'ready':'NO','issue':''}
    if digest(original)!=CAT['source_sha256'][str(original.relative_to(ROOT))]:
        record['issue']='Tệp gốc đã thay đổi, dừng nghiệm thu.';rows.append(record);continue
    for source,kind in [(good,'correct'),(bad,'incorrect')]:
        if not source.is_file(): continue
        got=grade_task(source,original,task)
        record[kind+'_file']=source.name
        record[kind+'_status']=got.status
        if kind=='correct' and got.status!='PASS':record['issue']+='Đáp án đúng không đạt; '
        if kind=='incorrect' and got.status!='FAIL':record['issue']+='Đáp án sai chưa bị xác định CHƯA ĐẠT; '
    if record['correct_status']=='PASS' and record['incorrect_status']=='FAIL':record['ready']='TWO_WAY_TEST_PASSED'
    rows.append(record)
now=datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
out=ROOT/('BAO_CAO_NGHIEM_THU_WINDOWS_'+now+'.csv')
with out.open('w',newline='',encoding='utf-8-sig') as f:
    w=csv.DictWriter(f,fieldnames=list(rows[0]));w.writeheader();w.writerows(rows)
counts=Counter(r['ready'] for r in rows)
print('MOS VHU V14 – KIEM THU HAI CHIEU / REAL OFFICE SAVED FILES')
print('TASK',len(rows),'DU DIEU KIEN THU HAI CHIEU',counts['TWO_WAY_TEST_PASSED'])
print('Tep dap an dung duoc nop:',sum(bool(x['correct_file']) for x in rows))
print('Tep dap an sai duoc nop:',sum(bool(x['incorrect_file']) for x in rows))
print('Bao cao:',out)
print('Chi duoc coi la da nghiem thu khi giang vien kiem tra lai bao cao, tep ket qua, va moi cach lam dung thay the.')
if counts['TWO_WAY_TEST_PASSED']!=len(rows):sys.exit(2)
