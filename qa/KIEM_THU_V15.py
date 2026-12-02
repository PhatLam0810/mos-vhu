"""Reproducible local regression tests; not actual Microsoft Office 365 certification."""
import sys, json, tempfile, time, shutil, hashlib
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from moslab.grade import grade_task
from moslab.exam_v15 import ordered_projects,exam_summary,DURATION_SECONDS
from moslab.wrap_v15 import prepare_attempt,WP, pictures, mode
from moslab.session_files import digest
C=json.loads((ROOT/'moslab/catalog.json').read_text())

def patch_wrap(path,which,kind):
    temp=path.with_name('patch.docx')
    with ZipFile(path) as z:
        r=E.fromstring(z.read('word/document.xml'))
        node=next(a[0] for a in pictures(z,r) if a[2]==which)
        old=next(x for x in node if E.QName(x).namespace==WP and E.QName(x).localname.startswith('wrap'))
        new=E.Element(f'{{{WP}}}{kind}',wrapText='bothSides')
        if kind=='wrapTight':
            polygon=E.SubElement(new,f'{{{WP}}}wrapPolygon',edited='0');E.SubElement(polygon,f'{{{WP}}}start',x='0',y='0')
            for x,y in [(0,21600),(21600,21600),(21600,0),(0,0)]:E.SubElement(polygon,f'{{{WP}}}lineTo',x=str(x),y=str(y))
        node.replace(old,new)
        with ZipFile(temp,'w') as out:
            for i in z.infolist():out.writestr(i,E.tostring(r,encoding='UTF-8',xml_declaration=True,standalone=True) if i.filename=='word/document.xml' else z.read(i.filename))
    temp.replace(path)

p=C['packs'][0]['projects'][0];t=p['tasks'][-1];base=ROOT/p['source'];assert t['id']=='W365_B1_P1_T6'
with tempfile.TemporaryDirectory() as d:
    dst=Path(d)/'attempt.docx';shutil.copy2(base,dst);prepare_attempt(dst,p['id'])
    assert grade_task(dst,base,t).status=='FAIL'
    patch_wrap(dst,'Picture 5','wrapTight');assert grade_task(dst,base,t).status=='FAIL'
    patch_wrap(dst,'Picture 7','wrapTight');assert grade_task(dst,base,t).status=='PASS'
    patch_wrap(dst,'Picture 7','wrapSquare');assert grade_task(dst,base,t).status=='FAIL'
    # Original master and all other document parts stay unchanged after preparation.
    shutil.copy2(base,dst);prepare_attempt(dst,p['id'])
    with ZipFile(base) as b,ZipFile(dst) as z:
        assert all(b.read(i)==z.read(i) for i in b.namelist() if i!='word/document.xml')
    assert digest(base)==C['source_sha256'][p['source']]
print('Tight: 4/4 correct/wrong-target cases; master hash unchanged.')
for pack in C['packs']:
    projects=ordered_projects(pack,True,True);n=sum(len(x['tasks']) for x in projects)
    for pr in projects:
        assert [t['num'] for t in pr['tasks']]==sorted(t['num'] for t in pr['tasks'])
        for task in pr['tasks']:
            assert 'video_urls' not in task
            for steps in task['hints'].values():assert steps and all('video' not in s.casefold() and 'mở word 365 trên bản sao' not in s.casefold() for s in steps)
    def reports(statuses):
        i=iter(statuses);return {pr['id']:{'items':[{'task_id':t['id'],'status':next(i)} for t in pr['tasks']]} for pr in projects}
    k=(7*n+9)//10
    assert exam_summary(projects,reports(['PASS']*k+['FAIL']*(n-k)))['status']=='PASS'
    assert exam_summary(projects,reports(['PASS']*(k-1)+['FAIL']*(n-k+1)))['status']=='FAIL'
    assert exam_summary(projects,reports(['PASS']*n))['score']==1000
    assert exam_summary(projects,{})['score']==0
    assert exam_summary(projects,reports(['PASS']*(k-1)+['REVIEW']+['FAIL']*(n-k)))['status']=='REVIEW'
    assert exam_summary(projects,{})['not_attempted']==n
    print(pack['id'],len(projects),n,'minimum correct:',k)
assert DURATION_SECONDS==3000
print('6/6 mock exam structures and scoring thresholds validated.')
if '--gui' in sys.argv:
    import tkinter as tk
    from moslab import app as module
    root=tk.Tk();a=module.MOSApp(root,preview=True)
    with tempfile.TemporaryDirectory() as d:
        module.DATA=Path(d);a.authenticated=True;a.verified_sid='QA001';a.sid.set('QA001');a.sname.set('GUI QA');a.auth.verify_access=lambda:True;a.sync_web=lambda:None
        a.start('W365_B1');root.update();a.select_task(0);a.open_hint();root.update();old=a.popup;assert old.winfo_exists();a.select_task(1);assert not old.winfo_exists();a.open_expected();root.update();old=a.popup;a.select_task(2);a.open_expected();root.update();assert not old.winfo_exists();assert a.popup.winfo_exists();a.close_popup();a.session=None;a.mode.set('Testing');a.start('X365_B2');root.update()
        assert not any('Gợi ý' in str(w.cget('text')) for fr in root.winfo_children() for w in fr.winfo_children() if isinstance(w,tk.Button))
        a.submit_project();root.update();assert a.pi==1 and a.session['state']=='in_progress' and len(a.session['results'])==1
        a.end_epoch=time.time()-1;a.tick();root.update();assert a.session['state']=='completed' and a.session['finish_reason']=='timeout' and a.pi==1
        assert a.session['exam_summary']['total_tasks']==30 and a.session['exam_summary']['not_attempted']==20
        assert (a.folder/'exam_summary.json').exists();a.exam_home();root.update();assert a.session is None
    root.destroy();print('GUI preview: popup replacement, next project, timeout, summary persistence and return home passed.')
