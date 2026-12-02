"""Read-only checking of a saved real Office answer for a given project."""
import sys,re,json
from pathlib import Path
from moslab.grade import grade_task
ROOT=Path(__file__).resolve().parent
cat=json.loads((ROOT/'moslab/catalog.json').read_text())
projects={p['id']:p for pack in cat['packs'] for p in pack['projects']}
if len(sys.argv)>1: path=Path(sys.argv[1])
else:
 import tkinter as tk
 from tkinter import filedialog
 root=tk.Tk();root.withdraw();name=filedialog.askopenfilename(title='Chọn tệp bài làm đã lưu bằng Word/Excel',filetypes=[('Office','*.docx *.xlsx')]);root.destroy()
 if not name:sys.exit(0)
 path=Path(name)
if not path.is_file():raise SystemExit('Không tìm thấy tệp.')
match=re.search(r'[WX]365_B\d+_P\d+',path.stem,re.I)
project=match.group(0).upper() if match else ''
named=re.fullmatch(r'(Word|Excel) P(\d+) [–-] Project (\d+) [–-] Task (\d+)',path.stem,re.I)
selected=None
if named:
 project=('W' if named[1].casefold()=='word' else 'X')+f'365_B{named[2]}_P{named[3]}'
 selected=int(named[4])
if project not in projects:project=input('Nhập mã Project, ví dụ W365_B1_P1: ').strip().upper()
if project not in projects:raise SystemExit('Mã Project không hợp lệ.')
p=projects[project];base=ROOT/p['source'];rows=[]
if selected is None:
 raw=input('Nhập số Task cần kiểm tra (ALL chỉ khi muốn kiểm tra toàn Project): ').strip()
 if raw.upper()!='ALL':
  if not raw.isdigit():raise SystemExit('Số Task không hợp lệ.')
  selected=int(raw)
chosen=[t for t in p['tasks'] if selected is None or int(t['num'])==selected]
if not chosen:raise SystemExit('Không có Task được yêu cầu.')
for t in chosen:
 g=grade_task(path,base,t)
 row={'task':t['id'],'status':g.status,'detail':g.vi,'expected':g.expected,'observed':g.observed};rows.append(row);print(t['id'],g.status,g.vi)
out=ROOT/'KET_QUA_KIEM_TRA_FILE_DAP_AN.json';out.write_text(json.dumps(rows,ensure_ascii=False,indent=2),encoding='utf-8');print('Báo cáo:',out)
