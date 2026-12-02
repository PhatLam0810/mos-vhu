"""Validation before Windows build: six new MOS 365 source packs, no PPT or legacy bank."""
import json,sys
from pathlib import Path
from collections import Counter
ROOT=Path(__file__).resolve().parent
sys.path.insert(0,str(ROOT))
from moslab.grade import grade_task
from moslab.session_files import digest
from moslab.grading_v14 import R
from moslab.grading_v14_2 import TARGETS
cat=json.loads((ROOT/'moslab'/'catalog.json').read_text())
assert cat['version'].startswith('15.') and len(cat['packs'])==6
assert all(p['subject'] in ('Word','Excel') for p in cat['packs'])
items=[];starters=[]
for pack in cat['packs']:
 for p in pack['projects']:
  source=ROOT/p['source'];starters.append(source)
  assert source.is_file() and digest(source)==cat['source_sha256'][p['source']],p['source']
  for task in p['tasks']:
   assert task['hints']['vi'] and task['hints']['en'] and task['vi'] and task['en']
   state=grade_task(source,source,task).status
   assert state not in ('PASS','ERROR'),(task['id'],state)
   items.append((task['id'],state))
assert len(starters)==38 and len(items)==188
assert len(R)==164 and len(TARGETS)==24 and not (set(R)&set(TARGETS)),(len(R),len(TARGETS))
print('MOS VHU V15.3 KIEM TRA THANH CONG')
print('38 starter source files preserved, 188 unique tasks; mode Word+Excel only')
print('188 baseline status:',Counter(s for _,s in items),'0 falsely PASS; 0 ERROR')
print('V15.3 overrides selected V14.2 checks; master may already satisfy three answers. NOT fully approved in Microsoft 365.')
