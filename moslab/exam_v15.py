"""Deterministic task ordering and equal-weight 1000-point mock exam aggregation."""
import copy, secrets
from fractions import Fraction
DURATION_SECONDS=50*60
MAX_SCORE=1000
PASS_SCORE=700

def ordered_projects(pack,shuffle=False,testing=False):
    projects=copy.deepcopy(pack['projects'])
    for project in projects:project['tasks'].sort(key=lambda t:int(t['num']))
    if testing:
        n=sum(len(p['tasks']) for p in projects)
        if not (5<=len(projects)<=8 and 25<=n<=35 and all(1<=len(p['tasks'])<=7 for p in projects)):
            raise ValueError('Invalid mock exam structure (5–8 projects, 25–35 tasks, 1–7 tasks/project).')
    if shuffle:secrets.SystemRandom().shuffle(projects)
    return projects

def exam_summary(projects,reports):
    items=[]
    for p in projects:
        entries={x['task_id']:x for x in reports.get(p['id'],{}).get('items',[])}
        for t in p['tasks']:
            status=entries.get(t['id'],{}).get('status','NOT_ATTEMPTED')
            items.append({'project_id':p['id'],'task_id':t['id'],'num':t['num'],'status':status})
    n=len(items);passed=sum(x['status']=='PASS' for x in items);failed=sum(x['status']=='FAIL' for x in items)
    skipped=sum(x['status']=='NOT_ATTEMPTED' for x in items);pending=n-passed-failed-skipped
    # Round down: no pass caused merely by rounding up a sub-700 result.
    lo=passed*MAX_SCORE//n;hi=(passed+pending)*MAX_SCORE//n
    state='PASS' if lo>=PASS_SCORE else 'FAIL' if hi<PASS_SCORE else 'REVIEW'
    return {'total_tasks':n,'total_projects':len(projects),'passed':passed,'failed':failed,'not_attempted':skipped,
            'need_review':pending,'score':lo if not pending else None,'score_min':lo,'score_max':hi,
            'max_score':MAX_SCORE,'pass_score':PASS_SCORE,'status':state,'items':items,
            'weight_per_task':str(Fraction(MAX_SCORE,n))}
