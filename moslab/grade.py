"""Version 14 grading: source-specific MOS 365 Word/Excel rubrics.

Older V8.1 question-dependent rules were removed with the old question bank.
A manual or uncertain task is REVIEW, never an invented zero.
"""
from pathlib import Path
from dataclasses import dataclass


@dataclass
class Grade:
    status: str
    vi: str
    en: str
    expected: str = ''
    observed: str = ''


def result(ok,vi,en,expected='',observed=''):
    return Grade('PASS' if ok else 'FAIL',str(vi),str(en),str(expected),str(observed))


def review(vi='Cần giảng viên xác minh, không tính là sai.',
           en='Instructor verification needed; not counted as incorrect.',observed=''):
    return Grade('REVIEW',vi,en,observed=str(observed))


def grade_task(path,base,task,bridge=None):
    path=Path(path);base=Path(base)
    if not path.exists():return Grade('ERROR','Không tìm thấy tệp bài làm.','Student working file not found.')
    if not base.exists():return Grade('ERROR','Không tìm thấy tệp gốc.','Starter project not found.')
    try:
        from .grading_v14 import check as v14_check
        from .grading_v15_1 import check as v151_check
        from .grading_v15_3 import check as v153_check
        graded=v153_check(path,base,task.get('id'),bridge)
        if graded is None:graded=v151_check(path,base,task.get('id'),bridge)
        if graded is None:graded=v14_check(path,base,task)
        # An untouched master can never prove student accomplishment.
        if graded.status=='PASS' and path.resolve()==base.resolve():
            return review('Tệp gốc đã có thuộc tính này; không chấm Đạt khi sinh viên chưa thao tác.',
                          'The starter already contains this attribute; no student action has been verified.')
        # The user's own unsolved starter must never receive a PASS for a task.
        if graded.status=='PASS' and path.resolve()!=base.resolve():
            baseline=v153_check(base,base,task.get('id'))
            if baseline is None:baseline=v151_check(base,base,task.get('id'))
            if baseline is None:baseline=v14_check(base,base,task)
            if baseline.status=='PASS' and task.get('id') not in ('W365_B1_P1_T6','W365_B2_P4_T1','X365_B1_P4_T4'):
                return review('Tệp đề gốc đã thỏa điều kiện này; chưa xác nhận sinh viên làm thao tác mới.',
                              'The untouched starter already passes this condition. A new student action was not verified.')
        return graded
    except Exception as exc:
        return Grade('ERROR','Không đọc được kết quả: '+str(exc)[:180],
                     'Unable to inspect saved work: '+str(exc)[:180])


def project_report(path,base,project,bridge=None):
    items=[]
    for task in project['tasks']:
        graded=grade_task(path,base,task,bridge)
        if graded.status=='PASS' and Path(path).resolve()!=Path(base).resolve():
            baseline=grade_task(base,base,task,None)
            if baseline.status=='PASS':
                graded=review('Tiêu chí này đã thỏa mãn trong tệp mẫu; không thể xác nhận sinh viên vừa thực hiện thao tác.',
                              'Condition already satisfied in the starter; cannot verify a new student action.')
        items.append({'task_id':task['id'],'num':task['num'],'question_vi':task['vi'],'question_en':task['en'],
             'status':graded.status,'vi':graded.vi,'en':graded.en,
             'expected':graded.expected,'observed':graded.observed})
    passed=sum(t['status']=='PASS' for t in items)
    failed=sum(t['status']=='FAIL' for t in items)
    outstanding=sum(t['status'] not in ('PASS','FAIL') for t in items)
    return {'project':project['id'],'items':items,'verified_passed':passed,'verified_failed':failed,
        'need_review':outstanding,'score':round(passed/len(items)*1000) if items and outstanding==0 else None,
        'max_score':1000,'scoring_note':'Nonvalidated answers require instructor review.'}
