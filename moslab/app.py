"""MOS - Trung tâm Tin học VHU – bilingual project-based Office practice.
No exam automation; students work in a real Microsoft Office window.
"""
from pathlib import Path
from tkinter import ttk, messagebox, filedialog, simpledialog
import tkinter as tk
import json, csv, os, sys, shutil, time, datetime, re, subprocess, copy, secrets, threading, math
from .office_bridge import OfficeBridge
from .grade import grade_task, project_report
from .auth import AuthClient, AuthError
from .session_files import create_attempt_directory, fresh_project_copy, digest
from .wrap_v15 import prepare_attempt
from .grading_v15_1 import prepare_additional
from .exam_v15 import ordered_projects, exam_summary, DURATION_SECONDS

# A one-file Windows build extracts signed application data into sys._MEIPASS.
# The distributed EXE does not load an editable auth_config.json beside itself.
BASE=Path(getattr(sys,'_MEIPASS',Path(__file__).resolve().parents[1]))
CLIENT_CONFIG=(BASE/'private'/'auth_config.json') if getattr(sys,'frozen',False) else (BASE/'auth_config.json')
DATA=Path.home()/'Documents'/'MOS_TTTH_VHU'/'BaiLam'
CAT=json.loads((BASE/'moslab'/'catalog.json').read_text(encoding='utf8'))
NAVY='#244582'; DARK='#173B76';TEAL='#285AA0';BG='#F3F7FC';MUTED='#586F89';WARN='#D79636'
L={
 'vi':{'title':'MOS - Trung tâm Tin học VHU','subtitle':'MOS 365 – Luyện tập Word và Excel theo Project',
       'student':'MSSV hoặc email','name':'Họ và tên','mode':'Chế độ','training':'MOS 365 · Luyện tập có hướng dẫn','testing':'MOS 365 · Thi thử',
       'start':'Bắt đầu thực hành','about':'38 Project · 188 Task · Tiếng Việt / English','shuffle':'Trộn thứ tự Project (Task luôn theo thứ tự)' ,
       'select':'Bộ đề thực hành','quit':'Thoát','project':'Project','task':'Nhiệm vụ','overview':'Tổng quan','previous':'◀ Trước', 'next':'Sau ▶',
       'hint':'Gợi ý từng bước','check':'Kiểm tra Task','submit':'Nộp Project','files':'Tệp hỗ trợ','review':'Xem kết quả',
       'grade':'Báo cáo chấm điểm','unverified':'CHƯA XÁC MINH','pass':'ĐẠT','fail':'CHƯA ĐẠT','error':'LỖI ĐỌC',
       'save':'Lưu bài','exit':'Kết thúc / Lưu','restart':'Làm lại từ bản gốc','elapsed':'Đã làm','nextproject':'Project tiếp','finished':'Đã đến Project cuối của bộ đề',
       'teacher':'Đánh giá của giảng viên','progress':'Đã kiểm tra','demo':'Chế độ xem trước: chưa mở Microsoft Office',
       'reportready':'Đã lưu báo cáo và trạng thái trong thư mục bài làm.',
       'password':'Mật khẩu', 'login':'Đăng nhập', 'logout':'Đăng xuất', 'login_prompt':'Đăng nhập để truy cập bộ đề luyện thi',
       'login_waiting':'Đang kiểm tra tài khoản trực tuyến…', 'invalid':'Mã số sinh viên hoặc mật khẩu không đúng.',
       'rate_limited':'Thử quá nhiều lần. Vui lòng thử lại sau 15 phút.',
       'not_configured':'Máy chủ chưa được cấu hình trong bản cài đặt; liên hệ Trung tâm.', 'inactive':'Tài khoản chưa được Trung tâm bật quyền dùng app MOS hoặc đã bị khóa.',
       'locked':'Đề này chưa mở cho bạn: hãy hoàn thành các đề trước trong khóa (như trên web) hoặc nâng cấp Premium.',
       'must_change':'Hãy đăng nhập trang web LearnNest một lần để đổi mật khẩu, sau đó đăng nhập lại ở đây.',
       'web_exams':'Đề từ web','web_submit':'Nộp bài lên web','web_hint':'Làm bài trong Word/Excel ở cửa sổ Office, nhớ lưu, rồi bấm Nộp bài.','web_none':'Chưa có đề nào từ web.','synced':'Đã đồng bộ kết quả lên web.', 'expired':'Đã hết hạn quyền ôn tập. Hãy liên hệ Trung tâm.',
       'offline':'Không kết nối được máy chủ. Hãy kiểm tra Internet và thử lại.', 'server_error':'Máy chủ xác thực đang gặp lỗi. Hãy liên hệ quản trị viên.'},
 'en':{'title':'MOS - Trung tâm Tin học VHU','subtitle':'MOS 365 practical Word and Excel projects',
       'student':'Student ID or email','name':'Full name','mode':'Mode','training':'MOS 365 · Guided practice','testing':'MOS 365 · Mock exam',
       'start':'Start practice','about':'38 projects · 188 practical tasks','shuffle':'Randomize projects (tasks stay in order)' ,
       'select':'Practice sets','quit':'Exit','project':'Project','task':'Task','overview':'Overview','previous':'◀ Previous','next':'Next ▶',
       'hint':'Step-by-step help','check':'Check task','submit':'Submit project','files':'Support files','review':'View results',
       'grade':'Grading report','unverified':'NEEDS REVIEW','pass':'PASS','fail':'NOT MET','error':'READ ERROR',
       'save':'Save document','exit':'Exit / Save','restart':'Reset original','elapsed':'Elapsed','nextproject':'Next project','finished':'This is the last project in the pack',
       'teacher':'Instructor review','progress':'Verified','demo':'Preview mode: Microsoft Office not launched',
       'reportready':'Report and session saved to student folder.',
       'password':'Password', 'login':'Sign in', 'logout':'Sign out', 'login_prompt':'Sign in to access MOS practice materials',
       'login_waiting':'Checking credentials online…', 'invalid':'Incorrect student ID or password.',
       'rate_limited':'Too many attempts. Try again in 15 minutes.',
       'not_configured':'This installation is not configured for the MOS server; contact the Center.', 'inactive':'Your account is not enabled for the MOS app, or it has been blocked.',
       'locked':'This exam is not unlocked yet: finish the earlier exams in the course (as on the web) or upgrade to Premium.',
       'must_change':'Sign in on the LearnNest website once to change your password, then sign in here again.',
       'web_exams':'Web exams','web_submit':'Submit to web','web_hint':'Work in the Word/Excel window, save, then press Submit.','web_none':'No web exams yet.','synced':'Results synced to the web.', 'expired':'Your MOS practice access has expired. Contact the Center.',
       'offline':'Cannot connect to the authentication server. Check Internet and try again.', 'server_error':'Authentication server error. Contact an administrator.'}}

def T(lang,key):return L[lang].get(key,key)
def clean(s):return re.sub(r'[^\w.-]+','_',s,flags=re.UNICODE)[:35] or 'student'
def atomic_json(path,obj):
    tmp=path.with_suffix('.tmp');tmp.write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding='utf8');os.replace(tmp,path)

class MOSApp:
 def __init__(self,root,preview=False):
    self.root=root;self.preview=preview;self.lang=tk.StringVar(value='vi');self.mode=tk.StringVar(value='Training');self.sid=tk.StringVar();self.sname=tk.StringVar();self.password=tk.StringVar();self.shuffle=tk.BooleanVar(value=False)
    self.auth=AuthClient(CLIENT_CONFIG);self.authenticated=False;self.verified_sid='';self.login_pending=False
    self.pack=None;self.projects=[];self.pi=0;self.ti=-1;self.session=None;self.folder=None;self.working=None
    self.bridge=OfficeBridge();self.history={};self.flags=set();self.hint_progress={};self.timerid=None;self.end_epoch=None;self.session_start_clock=None;self.project_start_clock=None
    self.popup=None;self.submitting=False;self.root.title('MOS 365 - Trung tâm Tin học VHU · V15.3');self.root.configure(bg=BG);self.root.geometry('1060x750')
    self.logo_header=tk.PhotoImage(file=str(BASE/'assets'/'logo_ttth_vhu_header.png'))
    self.logo_small=tk.PhotoImage(file=str(BASE/'assets'/'logo_ttth_vhu_small.png'))
    self.logo_login=tk.PhotoImage(file=str(BASE/'assets'/'logo_ttth_vhu_login.png'))
    try:self.root.iconphoto(True,self.logo_small)
    except Exception:pass
    self.root.protocol('WM_DELETE_WINDOW',self.quit_app);self.show_login()
 def close_popup(self):
    if self.popup is not None:
        try:self.popup.destroy()
        except tk.TclError:pass
        self.popup=None
 def popup_window(self):
    self.close_popup();self.popup=tk.Toplevel(self.root);return self.popup
 def clear(self):
    self.close_popup()
    if self.timerid:
        try:self.root.after_cancel(self.timerid)
        except Exception:pass
        self.timerid=None
    for w in self.root.winfo_children():w.destroy()
 def lbl(self,par,text,size=11,fg=NAVY,bg=None,bold=False,**kw):
    return tk.Label(par,text=text,font=('Segoe UI',size,'bold' if bold else 'normal'),fg=fg,bg=bg or par.cget('bg'),**kw)
 def btn(self,par,text,command,bg=TEAL,fg='white',**kw):
    opts=dict(font=('Segoe UI',10,'bold'),fg=fg,bg=bg,activebackground=DARK,activeforeground='white',relief='flat',bd=0,cursor='hand2',padx=11,pady=8)
    opts.update(kw)
    return tk.Button(par,text=text,command=command,**opts)
 def lang_selector(self,parent,callback=None):
    frame=tk.Frame(parent,bg=parent.cget('bg'));frame.pack(side='right',padx=9)
    for lang in ('vi','en'):
        btn=tk.Button(frame,text='Tiếng Việt' if lang=='vi' else 'English',bg=TEAL if self.lang.get()==lang else '#D9E5EB',
                      fg='white' if self.lang.get()==lang else NAVY,font=('Segoe UI',10,'bold'),relief='flat',padx=11,pady=6,
                      command=lambda v=lang:self.switch_lang(v));btn.pack(side='left',padx=2)
 def switch_lang(self,code):
    self.lang.set(code)
    if self.session and self.session.get('exam_summary'):self.show_exam_result(self.session['exam_summary'],self.session.get('finish_reason')=='timeout')
    elif self.session:self.show_dock()
    elif self.authenticated:self.show_home()
    else:self.show_login()
 def show_login(self):
    self.clear();self.root.geometry('840x695');self.root.configure(bg=BG)
    top=tk.Frame(self.root,bg=NAVY,pady=12);top.pack(fill='x')
    self.lbl(top,T(self.lang.get(),'title'),20,'white',NAVY,True).pack(side='left',padx=24)
    self.lang_selector(top)
    panel=tk.Frame(self.root,bg='white',highlightthickness=0)
    panel.pack(expand=True,fill='both',padx=95,pady=23)
    tk.Label(panel,image=self.logo_login,bg='white').pack(pady=(15,3))
    self.lbl(panel,T(self.lang.get(),'login_prompt'),13,NAVY,'white',True).pack(pady=(1,13))
    form=tk.Frame(panel,bg='white');form.pack(fill='x',padx=72)
    self.lbl(form,T(self.lang.get(),'student'),11,NAVY,'white',True).pack(anchor='w')
    student_field=tk.Entry(form,textvariable=self.sid,font=('Segoe UI',12),bd=1,relief='solid')
    student_field.pack(fill='x',ipady=7,pady=(4,13))
    self.lbl(form,T(self.lang.get(),'password'),11,NAVY,'white',True).pack(anchor='w')
    pw=tk.Entry(form,textvariable=self.password,font=('Segoe UI',12),show='●',bd=1,relief='solid')
    pw.pack(fill='x',ipady=7,pady=(4,13))
    pw.bind('<Return>',lambda event:self.begin_login())
    self.login_btn=self.btn(form,T(self.lang.get(),'login'),self.begin_login,bg=TEAL)
    self.login_btn.pack(fill='x',ipady=4,pady=(3,10))
    self.login_notice=self.lbl(form,'',10,WARN,'white',wraplength=460,justify='left')
    self.login_notice.pack(anchor='w',pady=(2,7))
    try:self.auth.endpoint()
    except AuthError as exc:self.login_notice.configure(text=T(self.lang.get(),exc.code))
    self.lbl(panel,'Trung tâm Tin học - Trường Đại học Văn Hiến',10,MUTED,'white').pack(side='bottom',pady=13)
    student_field.focus_set()

 def begin_login(self):
    if self.login_pending:return
    student_id=self.sid.get().strip();password=self.password.get()
    if not student_id or not password:
        self.login_notice.configure(text=T(self.lang.get(),'invalid'));return
    self.login_pending=True
    self.login_btn.configure(state='disabled')
    self.login_notice.configure(text=T(self.lang.get(),'login_waiting'))
    # Never store a plaintext password in a local report or configuration file.
    self.password.set('')
    def worker():
        try:result=self.auth.login(student_id,password);error=None
        except AuthError as exc:result=None;error=exc.code
        except Exception:result=None;error='server_error'
        finally:password_local=None
        try:self.root.after(0,lambda:self.login_finished(result,error))
        except (RuntimeError,tk.TclError):pass
    threading.Thread(target=worker,daemon=True).start()

 def login_finished(self,result,error):
    self.login_pending=False
    if result is None:
        self.authenticated=False
        if hasattr(self,'login_btn'):self.login_btn.configure(state='normal')
        if hasattr(self,'login_notice'):self.login_notice.configure(text=T(self.lang.get(),error or 'server_error'))
        return
    self.authenticated=True
    self.verified_sid=result['student_id']
    self.sid.set(result['student_id'])
    self.sname.set(result['full_name'])
    self.show_home()

 def logout(self):
    if self.session:return
    self.auth.logout();self.authenticated=False;self.verified_sid='';self.sid.set('');self.sname.set('');self.password.set('')
    self.show_login()

 def show_home(self):
    if not self.authenticated:return self.show_login()
    self.clear();self.root.geometry('1050x740');self.root.configure(bg=BG)
    top=tk.Frame(self.root,bg=NAVY,pady=8);top.pack(fill='x')
    tk.Label(top,image=self.logo_header,bg=NAVY,bd=0).pack(side='left',padx=(20,12),pady=3)
    self.lbl(top,T(self.lang.get(),'title'),19,'white',NAVY,True).pack(side='left',padx=7)
    self.lang_selector(top)
    self.btn(top,T(self.lang.get(),'logout'),self.logout,bg='#49648B',padx=7,pady=5).pack(side='right',padx=7)
    main=tk.Frame(self.root,bg=BG);main.pack(fill='both',expand=True,padx=35,pady=21)
    self.lbl(main,T(self.lang.get(),'subtitle'),13,MUTED,BG).pack(anchor='w')
    self.lbl(main,T(self.lang.get(),'about'),13,TEAL,BG,True).pack(anchor='w',pady=(4,15))
    row=tk.Frame(main,bg=BG);row.pack(fill='x')
    for name,var in [('student',self.sid),('name',self.sname)]:
        col=tk.Frame(row,bg=BG);col.pack(side='left',fill='x',expand=True,padx=(0,14))
        self.lbl(col,T(self.lang.get(),name),11,NAVY,BG,True).pack(anchor='w')
        tk.Entry(col,textvariable=var,font=('Segoe UI',12),relief='solid',bd=1,state='readonly',readonlybackground='#EAF1FA').pack(fill='x',ipady=7,pady=(5,12))
    modebar=tk.Frame(main,bg=BG);modebar.pack(fill='x',pady=(0,12))
    self.lbl(modebar,T(self.lang.get(),'mode')+': ',11,NAVY,BG,True).pack(side='left')
    for mode in ('Training','Testing'):
        tk.Radiobutton(modebar,text=T(self.lang.get(),mode.lower()),variable=self.mode,value=mode,bg=BG,fg=NAVY,
                       selectcolor='#E1F3F2',font=('Segoe UI',10)).pack(side='left',padx=10)
    tk.Checkbutton(main,text=T(self.lang.get(),'shuffle'),variable=self.shuffle,bg=BG,fg=NAVY,activebackground=BG,
                   font=('Segoe UI',11,'bold'),selectcolor='#E0ECFC').pack(anchor='w',pady=(0,12))
    self.lbl(main,T(self.lang.get(),'select'),13,NAVY,BG,True).pack(anchor='w',pady=(2,9))
    # MOS 365 - Word and Excel only; PPT remains hidden pending new task validation.
    notebook=ttk.Notebook(main);notebook.pack(fill='both',expand=True,pady=(5,7))
    for subject in ('Word','Excel'):
        panel=tk.Frame(notebook,bg=BG);notebook.add(panel,text=subject+' 365')
        for i,pack in enumerate(p for p in CAT['packs'] if p['subject']==subject):
            card=tk.Frame(panel,bg='white',highlightthickness=1,highlightbackground='#D9E3EA')
            card.pack(fill='x',padx=8,pady=7)
            heading=tk.Frame(card,bg='white');heading.pack(fill='x',padx=15,pady=9)
            self.lbl(heading,pack['name'][self.lang.get()],13,NAVY,'white',True).pack(side='left',padx=(2,14))
            cnt=sum(len(p['tasks']) for p in pack['projects'])
            self.lbl(heading,f"{len(pack['projects'])} Project · {cnt} Task",10,MUTED,'white').pack(side='left')
            self.btn(heading,T(self.lang.get(),'start'),lambda id=pack['id']:self.start(id),padx=12,pady=5).pack(side='right')
 def start(self,pack_id):
    if not self.authenticated or self.sid.get().strip()!=self.verified_sid:
        messagebox.showerror('MOS - VHU',T(self.lang.get(),'login_prompt'));self.show_login();return
    # Check remote enrollment once more before giving access to practice.
    try:
        self.auth.verify_access()
    except AuthError as exc:
        self.authenticated=False
        messagebox.showerror('MOS - VHU',T(self.lang.get(),exc.code))
        self.auth.logout();self.show_login();return
    if not self.sid.get().strip() or not self.sname.get().strip():
        messagebox.showwarning('MOS - VHU','Nhập mã sinh viên và họ tên / Enter student ID and name.');return
    if os.name!='nt' and not self.preview:
        messagebox.showerror('MOS - VHU','Cần chạy trên Windows với Word/Excel desktop. / Windows with desktop Office required.');return
    self.pack=next(x for x in CAT['packs'] if x['id']==pack_id)
    try:self.projects=ordered_projects(self.pack,self.shuffle.get(),self.mode.get()=='Testing')
    except ValueError as exc:
        messagebox.showerror('MOS - VHU',str(exc));return
    self.pi=0;self.ti=-1;self.history={};self.flags=set();self.submitting=False
    self.folder=create_attempt_directory(DATA,self.sid.get(),pack_id)
    # Copy only this practice's materials; preserve their original filenames for Office Insert dialogs.
    # The HoTro/Documents copy maps to the "Documents folder" mentioned in source questions.
    resource_pack=BASE/'support'/pack_id
    if resource_pack.exists():
        shutil.copytree(resource_pack,self.folder/'HoTro'/'Documents',dirs_exist_ok=True)
        shutil.copytree(resource_pack,self.folder/'HoTro',dirs_exist_ok=True)
    else:
        (self.folder/'HoTro').mkdir(parents=True,exist_ok=True)
    self.session_start_clock=time.monotonic();self.project_start_clock=None
    self.end_epoch=time.time()+DURATION_SECONDS if self.mode.get()=='Testing' else None
    self.session={'client_id':secrets.token_hex(8),'student_id':self.sid.get().strip(),'student_name':self.sname.get().strip(),'lang':self.lang.get(),
                  'pack':pack_id,'mode':self.mode.get(),'project_index':0,'started':datetime.datetime.now().isoformat(timespec='seconds'),
                  'ends_epoch':self.end_epoch,'results':{},'flags':{},'state':'in_progress',
                  'elapsed_seconds':0,'fresh_starters':True,'app_version':'15.1',
                  'shuffle_enabled':bool(self.shuffle.get()),
                  'project_order':[p['id'] for p in self.projects],
                  'task_orders':{p['id']:[t['id'] for t in p['tasks']] for p in self.projects}}
    self.persist();self.open_project()
 def persist(self):
    if self.session:
        self.session['project_index']=self.pi;self.session['lang']=self.lang.get();self.session['ends_epoch']=self.end_epoch if self.end_epoch is not None else self.session.get('ends_epoch')
        if self.session_start_clock is not None:self.session['elapsed_seconds']=round(time.monotonic()-self.session_start_clock)
        atomic_json(self.folder/'session.json',self.session)
 def project(self):return self.projects[self.pi]
 def open_project(self):
    p=self.project();src=BASE/p['source'];self.working=self.folder/f'{p["id"]}{src.suffix}'
    if not self.working.exists():
        try:
            fresh_project_copy(src,self.working,CAT.get('source_sha256',{}).get(p['source']))
            prepare_attempt(self.working,p['id'])
            prepare_additional(self.working,p['id'])
        except Exception as e:
            messagebox.showerror('MOS - VHU',f'Tệp đề gốc không hợp lệ / Original starter invalid: {e}')
            self.session=None;self.show_home();return
    self.project_start_clock=time.monotonic()
    screenw=self.root.winfo_screenwidth();screenh=self.root.winfo_screenheight();dh=max(338,min(410,int(screenh*.47)))
    if not self.preview:
        try:self.bridge.open(self.pack['subject'],self.working,screenh-dh-6,screenw)
        except Exception as e:
            messagebox.showerror('Microsoft Office',f'Không thể mở tệp trong Office: {e}');self.session=None;self.show_home();return
    self.root.geometry(f'{screenw}x{dh}+0+{screenh-dh}')
    try:self.root.attributes('-topmost',False)
    except Exception:pass
    self.show_dock()
 def show_dock(self):
    self.clear();self.root.configure(bg='white');p=self.project();lang=self.lang.get()
    header=tk.Frame(self.root,bg=NAVY,height=49);header.pack(fill='x');header.pack_propagate(False)
    # The inner header intentionally has no logo; the small image had a white square background.
    self.lbl(header,f"{self.pack['subject'].upper()} · {T(lang,'project')} {self.pi+1}/{len(self.projects)}  |  {p['title'][lang]}",13,'white',NAVY,True).pack(side='left',padx=(14,18))
    self.lang_selector(header)
    testing=self.mode.get()=='Testing'
    self.btn(header,('Nộp bài thi' if lang=='vi' else 'Finish exam') if testing and self.pi==len(self.projects)-1 else T(lang,'submit'),self.submit_project,bg=WARN).pack(side='right',padx=7,pady=5)
    self.clock=tk.Label(header,text='--:--',bg=NAVY,fg='#FFD19A',font=('Consolas',13,'bold'));self.clock.pack(side='right',padx=16)
    row=tk.Frame(self.root,bg='#EAF1F6',height=47);row.pack(fill='x');row.pack_propagate(False)
    self.task_buttons=[]
    self.btn(row,T(lang,'overview'),lambda:self.select_task(-1),bg=DARK).pack(side='left',padx=(12,4),pady=5)
    for i,t in enumerate(p['tasks']):
        z=self.btn(row,f"Task {t['num']}",lambda i=i:self.select_task(i),bg='#5C7D91',padx=9,pady=7)
        z.pack(side='left',padx=3,pady=5);self.task_buttons.append(z)
    middle=tk.Frame(self.root,bg='white');middle.pack(fill='both',expand=True,padx=17,pady=8)
    self.question=tk.Text(middle,font=('Segoe UI',12),wrap='word',height=5,relief='flat',fg=NAVY,bg='white',padx=9,pady=7)
    self.question.pack(fill='both',expand=True);self.question.configure(state='disabled')
    # Keep the help button visible in a dedicated primary toolbar.
    # Earlier builds placed it after several right-packed navigation buttons;
    # on narrow screens it was clipped out of sight.
    toolbar=tk.Frame(self.root,bg='#EFF5F8',height=51);toolbar.pack(fill='x');toolbar.pack_propagate(False)
    if self.mode.get()=='Training':
        self.hint_button=self.btn(toolbar,'💡 '+T(lang,'hint'),self.open_hint,bg='#16735E',padx=12,pady=8)
        self.hint_button.pack(side='left',padx=(13,5),pady=6)
        self.btn(toolbar,T(lang,'check'),self.check_current,bg=TEAL,padx=10,pady=8).pack(side='left',padx=5,pady=6)
        self.btn(toolbar,'Gợi ý kết quả' if lang=='vi' else 'Expected result',self.open_expected,bg='#37678A',padx=8,pady=8).pack(side='left',padx=5,pady=6)
    if self.mode.get()=='Training':
        self.btn(toolbar,T(lang,'restart'),self.reset_project,bg='#B75F36',padx=8,pady=8).pack(side='left',padx=5,pady=6)
    self.btn(toolbar,T(lang,'files'),self.show_support,bg='#668799',padx=8,pady=8).pack(side='left',padx=5,pady=6)
    if not testing:self.btn(toolbar,T(lang,'review'),self.view_report,bg='#668799',padx=8,pady=8).pack(side='left',padx=5,pady=6)
    else:self.lbl(toolbar,f'{sum(len(x["tasks"]) for x in self.projects)} Task · 50 min · 700/1000',11,NAVY,'#EFF5F8',True).pack(side='left',padx=8)
    foot=tk.Frame(self.root,bg='#E6EEF5',height=46);foot.pack(fill='x');foot.pack_propagate(False)
    self.label=self.lbl(foot,'',10,MUTED,'#E6EEF5');self.label.pack(side='left',padx=13)
    self.btn(foot,('Kết thúc thi' if lang=='vi' else 'End exam') if testing else T(lang,'exit'),self.finish_early if testing else self.quit_app,bg='#668799',padx=7,pady=6).pack(side='right',padx=(4,13),pady=5)
    self.btn(foot,T(lang,'next'),lambda:self.select_task(min(self.ti+1,len(p['tasks'])-1)),bg=DARK,padx=9,pady=6).pack(side='right',padx=4,pady=5)
    self.btn(foot,T(lang,'previous'),lambda:self.select_task(max(self.ti-1,0)),bg=DARK,padx=9,pady=6).pack(side='right',padx=4,pady=5)
    self.select_task(self.ti if self.ti>=0 else -1);self.tick()
 def select_task(self,i):
    self.close_popup();self.ti=i;p=self.project();lang=self.lang.get()
    if i==-1:
        text=(f"{p['title'][lang]} · {len(p['tasks'])} Task\n\n"+
              ("Làm bài trong Word/Excel thật ở phía trên. Tất cả Task cùng Project sử dụng cùng tệp. Lưu Ctrl+S trước khi chấm.\n" if lang=='vi' else
               "Work in the real Office window above. All tasks in this project use the same file. Save with Ctrl+S before checking.\n"))
        if self.preview:text+='\n'+T(lang,'demo')
    else:
        task=p['tasks'][i]
        # Original task ID remains internal for grading and shuffled order only.
        text=f"TASK {task['num']} ({i+1}/{len(p['tasks'])})\n\n{task[lang]}"
    self.question.configure(state='normal');self.question.delete('1.0','end');self.question.insert('1.0',text);self.question.configure(state='disabled')
    for k,z in enumerate(self.task_buttons):z.configure(bg=TEAL if k==i else '#5C7D91')
    self.label.configure(text='' if i<0 else ('Đang thực hành / In progress' if lang=='vi' else 'Working on task'))
 def tick(self):
    if self.submitting:
        self.timerid=self.root.after(250,self.tick);return
    if self.end_epoch:
        left=max(0,math.ceil(self.end_epoch-time.time()))
        if hasattr(self,'clock'):self.clock.configure(text=f'{left//60:02}:{left%60:02}')
        if left<=0:
            self.finish_exam(timeout=True);return
    else:
        elapsed=max(0,int(time.monotonic()-(self.session_start_clock or time.monotonic())))
        h,rem=divmod(elapsed,3600);m,sec=divmod(rem,60)
        if hasattr(self,'clock'):self.clock.configure(text=f'{T(self.lang.get(),"elapsed")}: {h:02}:{m:02}:{sec:02}')
    self.timerid=self.root.after(1000,self.tick)
 def reset_project(self):
    """Discard only the current attempt's project work, then reopen untouched master."""
    if self.mode.get()!='Training' or not self.session:return
    msg=('Mọi chỉnh sửa trong Project hiện tại sẽ bị hủy. Khởi động lại từ tệp đề gốc?' if self.lang.get()=='vi'
         else 'Discard all work on this project and restore the original starter?')
    if not messagebox.askyesno('MOS - VHU',msg):return
    project=self.project();starter=BASE/project['source']
    try:
        self.bridge.close_doc()  # Word/Excel: discard without saving
        fresh_project_copy(starter,self.working,CAT.get('source_sha256',{}).get(project['source']))
        prepare_attempt(self.working,project['id'])
        prepare_additional(self.working,project['id'])
        self.history={k:v for k,v in self.history.items() if not k.startswith(project['id']+'_')}
        self.session['results'].pop(project['id'],None)
        self.session.setdefault('resets',{}).setdefault(project['id'],0)
        self.session['resets'][project['id']]+=1
        self.persist()
        if not self.preview:
            sw=self.root.winfo_screenwidth();sh=self.root.winfo_screenheight()
            self.bridge.open(self.pack['subject'],self.working,sh-max(338,min(410,int(sh*.47)))-6,sw)
        self.ti=-1;self.show_dock()
    except Exception as exc:
        messagebox.showerror('MOS - VHU',str(exc))

 def safe_save(self):
    if not self.preview:
        try:self.bridge.save();return True
        except Exception as e:
            messagebox.showwarning('Ctrl+S',f'Chưa lưu được tài liệu đang mở:\n{e}\nHãy hoàn tất các hộp thoại Office và thử lại.');return False
    return True
 def check_current(self):
    if self.ti<0 or self.mode.get()!='Training':return
    self.close_popup()
    if not self.safe_save():return
    t=self.project()['tasks'][self.ti];g=grade_task(self.working,BASE/self.project()['source'],t,self.bridge)
    self.history[t['id']]=g
    self.label.configure(text=f"{T(self.lang.get(),{'PASS':'pass','FAIL':'fail','REVIEW':'unverified','ERROR':'error'}.get(g.status,'unverified'))}: {g.vi if self.lang.get()=='vi' else g.en}"[:140])
    self.show_diagnostics(t,g)
 def show_diagnostics(self,task,g):
    lang=self.lang.get();win=self.popup_window();win.title('MOS - VHU · Task diagnosis');win.geometry('710x500');win.configure(bg='white')
    status={'PASS':T(lang,'pass'),'FAIL':T(lang,'fail'),'REVIEW':T(lang,'unverified'),'ERROR':T(lang,'error')}[g.status]
    self.lbl(win,'TASK '+str(task['num'])+' · '+status,17,TEAL if g.status=='PASS' else NAVY,'white',True).pack(anchor='w',padx=22,pady=16)
    body=tk.Text(win,wrap='word',font=('Segoe UI',11),padx=15,pady=15,relief='flat')
    body.pack(fill='both',expand=True,padx=18,pady=(0,15))
    msg=(g.vi if lang=='vi' else g.en)
    if g.expected: msg+='\n\n'+('Tiêu chí cần đạt: ' if lang=='vi' else 'Expected result: ')+g.expected
    if g.observed: msg+='\n\n'+('Giá trị quan sát: ' if lang=='vi' else 'Observed result: ')+g.observed
    if g.status=='REVIEW':
        msg+='\n\n'+('Chưa xác minh không có nghĩa là làm sai. Hãy lưu tệp và gửi giảng viên đối chiếu.' if lang=='vi' else 'NEEDS REVIEW does not mean incorrect; save your work for instructor verification.')
    body.insert('1.0',msg);body.configure(state='disabled')
    self.btn(win,'OK',win.destroy).pack(side='bottom',pady=8)
 def open_hint(self):
    if self.mode.get()!='Training':return
    self.close_popup()
    if self.ti<0:
        messagebox.showinfo('MOS - VHU', 'Hãy chọn Task để xem hướng dẫn. / Select a Task to see step-by-step help.');return
    task=self.project()['tasks'][self.ti]
    lang=self.lang.get()
    steps=task['hints'][lang]
    w=self.popup_window()
    w.title(("Gợi ý chi tiết" if lang=='vi' else 'Detailed task guide')+f' – TASK {task["num"]} ({self.ti+1}/{len(self.project()["tasks"])})')
    w.geometry('840x650')
    w.minsize(650,460)
    w.configure(bg='white')
    w.transient(self.root)
    self.lbl(w,("HƯỚNG DẪN THEO TỪNG BƯỚC" if lang=='vi' else 'STEP-BY-STEP INSTRUCTIONS')+
                f' · TASK {task["num"]} ({self.ti+1}/{len(self.project()["tasks"])})',16,NAVY,'white',True).pack(anchor='w',padx=20,pady=(17,8))
    frame=tk.Frame(w,bg='white')
    frame.pack(fill='both',expand=True,padx=17,pady=(0,9))
    scroll=tk.Scrollbar(frame,orient='vertical')
    scroll.pack(side='right',fill='y')
    box=tk.Text(frame,wrap='word',font=('Segoe UI',11),relief='flat',bg='white',fg=NAVY,
                padx=12,pady=11,yscrollcommand=scroll.set,spacing1=3,spacing3=7)
    box.pack(fill='both',expand=True)
    scroll.configure(command=box.yview)
    box.tag_configure('heading',font=('Segoe UI',11,'bold'),foreground=TEAL,spacing3=6)
    box.tag_configure('question',font=('Segoe UI',11),foreground='#244582',spacing3=14)
    box.tag_configure('stepnum',font=('Segoe UI',11,'bold'),foreground='#11735C')
    box.tag_configure('step',font=('Segoe UI',11),foreground='#18344E',lmargin1=32,lmargin2=32,spacing3=12)
    box.insert('end',('YÊU CẦU CỦA ĐỀ\n' if lang=='vi' else 'EXAM TASK\n'),'heading')
    box.insert('end',task[lang]+'\n\n','question')
    box.insert('end',('CÁCH THỰC HIỆN\n' if lang=='vi' else 'HOW TO COMPLETE\n'),'heading')
    for i,step in enumerate(steps,1):
        box.insert('end',f'{i}.  ','stepnum')
        box.insert('end',step+'\n','step')
    box.configure(state='disabled')
    actionbar=tk.Frame(w,bg='white');actionbar.pack(fill='x',padx=22,pady=(1,13))
    self.btn(actionbar,'Đóng' if lang=='vi' else 'Close',w.destroy).pack(side='right')
    # Tk Pack order must reserve footer height before the expanding Text widget.
    actionbar.pack_forget();frame.pack_forget()
    actionbar.pack(side='bottom',fill='x',padx=22,pady=(1,13))
    frame.pack(fill='both',expand=True,padx=17,pady=(0,9))
    w.lift()
 def open_expected(self):
    if self.mode.get()!='Training' or self.ti<0:return
    task=self.project()['tasks'][self.ti];vi=self.lang.get()=='vi';w=self.popup_window()
    w.title(('Gợi ý kết quả' if vi else 'Expected result')+f' – Task {task["num"]}');w.geometry('740x380');w.configure(bg='white');w.transient(self.root)
    self.lbl(w,('KẾT QUẢ CẦN ĐẠT' if vi else 'EXPECTED RESULT')+f' · TASK {task["num"]}',16,NAVY,'white',True).pack(anchor='w',padx=20,pady=14)
    expected=task.get('rubric_expected_vi') if vi else None
    if task['id']=='W365_B1_P1_T6':expected='Ảnh trong mục Unmolding Your Bake có Wrap Text = Tight.' if vi else 'The picture in Unmolding Your Bake has Tight text wrapping.'
    text=tk.Text(w,wrap='word',font=('Segoe UI',12),padx=14,pady=14,relief='flat');text.pack(fill='both',expand=True,padx=16,pady=6)
    text.insert('1.0',expected or task[self.lang.get()]);text.configure(state='disabled')
    self.btn(w,'Đóng' if vi else 'Close',w.destroy).pack(pady=12)
 def show_support(self):
    p=self.folder/'HoTro'
    if os.name=='nt':os.startfile(str(p))
    else:messagebox.showinfo('Support',str(p))
 def submit_project(self,auto=False):
    if self.mode.get()=='Testing':
        if self.submitting or not self.session or self.session['state']!='in_progress':return
        if self.pi==len(self.projects)-1:return self.finish_exam()
        if self.end_epoch and time.time()>=self.end_epoch:return self.finish_exam(timeout=True)
        self.submitting=True
        try:
            if not self.safe_save():return
            self.record_exam_project()
            if self.end_epoch and time.time()>=self.end_epoch:
                self.submitting=False;return self.finish_exam(timeout=True,already_recorded=True)
            self.bridge.close_doc();self.pi+=1;self.ti=-1;self.persist();self.open_project()
        except Exception as exc:messagebox.showerror('MOS - VHU',str(exc))
        finally:
            self.submitting=False
            if self.session and self.session['state']=='in_progress' and self.end_epoch and time.time()>=self.end_epoch:self.finish_exam(timeout=True)
        return
    if not self.safe_save():
        if not auto:return
        # The draft remains available; a failed autosave cannot be treated as proof of an incorrect task.
    pr=self.project();report=project_report(self.working,BASE/pr['source'],pr,self.bridge)
    self.session['results'][pr['id']]=report
    report['elapsed_seconds']=round(time.monotonic()-(self.project_start_clock or time.monotonic()))
    atomic_json(self.folder/f'{pr["id"]}_report.json',report);self.persist();self.sync_web()
    if not auto:self.view_report(report)
    if self.pi<len(self.projects)-1:
        if not auto and not messagebox.askyesno('MOS - VHU',T(self.lang.get(),'nextproject')+'?'):return
        try:self.bridge.close_doc()
        except Exception:pass
        self.pi+=1;self.ti=-1;self.persist();self.open_project()
    else:
        self.session['state']='completed';self.persist();self.sync_web()
        if auto:messagebox.showinfo('MOS - VHU',T(self.lang.get(),'finished'))
 def record_exam_project(self,save_failed=False):
    pr=self.project()
    if save_failed:
        report={'project':pr['id'],'items':[{'task_id':t['id'],'num':t['num'],'status':'ERROR','vi':'Không lưu được bài khi hết giờ.','en':'Unable to save at deadline.'} for t in pr['tasks']], 'verified_passed':0,'verified_failed':0,'need_review':len(pr['tasks']),'score':None,'max_score':1000}
    else:report=project_report(self.working,BASE/pr['source'],pr,self.bridge)
    self.session['results'][pr['id']]=report
    report['elapsed_seconds']=round(time.monotonic()-(self.project_start_clock or time.monotonic()))
    atomic_json(self.folder/f'{pr["id"]}_report.json',report);self.persist()
 def finish_early(self):
    if self.submitting or not self.session or self.session['state']!='in_progress':return
    if messagebox.askyesno('MOS - VHU','Kết thúc bài thi? Các Project chưa làm sẽ nhận 0 điểm. / End exam? Unattempted projects receive zero.'):
        self.finish_exam()
 def finish_exam(self,timeout=False,already_recorded=False):
    if self.submitting or not self.session or self.session['state']!='in_progress':return
    self.submitting=True;self.close_popup()
    try:
        failed=False
        if not already_recorded and not self.preview:
            try:self.bridge.save()
            except Exception:
                if not timeout:
                    messagebox.showwarning('MOS - VHU','Không lưu được bài. Hãy đóng hộp thoại Office và thử nộp lại. / Unable to save. Close Office dialogs and retry.');return
                failed=True
        if not already_recorded:self.record_exam_project(failed)
        timeout=timeout or bool(self.end_epoch and time.time()>=self.end_epoch)
        # No new project may start at the deadline; all remaining tasks get zero.
        summary=exam_summary(self.projects,self.session['results'])
        self.session['exam_summary']=summary;self.session['finish_reason']='timeout' if timeout else 'submitted'
        self.session['state']='completed';self.end_epoch=None;self.persist()
        atomic_json(self.folder/'exam_summary.json',summary);self.sync_web()
        try:self.bridge.close()
        except Exception:pass
        self.show_exam_result(summary,timeout)
    finally:
        self.submitting=False
        if self.session and self.session['state']=='in_progress' and self.end_epoch and time.time()>=self.end_epoch:
            self.root.after(1,lambda:self.finish_exam(timeout=True))
 def show_exam_result(self,r,timeout=False):
    self.clear();self.root.geometry('860x680');self.root.configure(bg=BG);lang=self.lang.get();vi=lang=='vi'
    self.lbl(self.root,'KẾT QUẢ THI THỬ MOS 365' if vi else 'MOS 365 MOCK EXAM RESULT',21,NAVY,BG,True).pack(pady=(24,10))
    if timeout:self.lbl(self.root,'Đã hết 50 phút – bài thi đã tự động kết thúc.' if vi else '50 minutes elapsed – exam ended automatically.',11,WARN,BG).pack()
    status={'PASS':('ĐẠT','PASS'),'FAIL':('CHƯA ĐẠT','NOT PASSED'),'REVIEW':('CẦN XÁC MINH','NEEDS REVIEW')}[r['status']][0 if vi else 1]
    score=f"{r['score']}/1000" if r['score'] is not None else f"{r['score_min']}–{r['score_max']}/1000"
    self.lbl(self.root,score,32,TEAL,BG,True).pack(pady=10)
    self.lbl(self.root,status,17,TEAL if r['status']=='PASS' else WARN,BG,True).pack()
    if r['need_review']:self.lbl(self.root,'Điểm tạm tính theo khoảng; cần giảng viên xác minh các Task còn lại.' if vi else 'Provisional score range; unresolved tasks need instructor verification.',11,WARN,BG,wraplength=750).pack(pady=5)
    self.lbl(self.root,f"{r['total_projects']} Project · {r['total_tasks']} Task · 700/1000",12,NAVY,BG,True).pack(pady=8)
    labels=('Đạt','Chưa đạt','Chưa làm','Cần xác minh') if vi else ('Passed','Failed','Unattempted','Needs review')
    self.lbl(self.root,'  |  '.join(f'{k}: {r[v]}' for k,v in zip(labels,('passed','failed','not_attempted','need_review'))),11,NAVY,BG).pack(pady=5)
    table=ttk.Treeview(self.root,columns=('project','task','status'),show='headings',height=9)
    for k,title,width in [('project','Project',320),('task','Task',90),('status','Trạng thái' if vi else 'Status',180)]:table.heading(k,text=title);table.column(k,width=width,anchor='center')
    st=dict(zip(('PASS','FAIL','NOT_ATTEMPTED','REVIEW','ERROR'),(labels[0],labels[1],labels[2],labels[3],labels[3])))
    for x in r['items']:table.insert('', 'end',values=(x['project_id'],x['num'],st.get(x['status'],labels[3])))
    table.pack(fill='both',expand=True,padx=25,pady=10)
    self.btn(self.root,'Về trang chủ' if vi else 'Back to home',self.exam_home).pack(pady=15)
 def exam_home(self):
    self.session=None;self.end_epoch=None;self.show_home()
 def sync_web(self):
    """Gui ket qua rut gon cua phien len web (nen, khong chan giao dien)."""
    s=self.session
    if not s:return
    payload={'clientSessionId':s['client_id'],'pack':s['pack'],'mode':s['mode'],'state':s['state'],
             'startedAt':datetime.datetime.fromisoformat(s['started']).astimezone().isoformat(),
             'results':{k:{'passed':r['verified_passed'],'failed':r['verified_failed'],'review':r['need_review']} for k,r in s['results'].items()}}
    threading.Thread(target=lambda:self.auth.sync_session(payload),daemon=True).start()
 def view_report(self,report=None):
    if self.mode.get()=='Testing':return
    if report is None:
        pr=self.project()
        if not self.safe_save():return
        report=project_report(self.working,BASE/pr['source'],pr,self.bridge)
    lang=self.lang.get();w=self.popup_window();w.title(T(lang,'grade'));w.geometry('940x590');w.configure(bg='white')
    verified=report['verified_passed']+report['verified_failed'];total=len(report['items'])
    header=(f"{report['project']} | {T(lang,'progress')}: {verified}/{total} | {T(lang,'pass')}: {report['verified_passed']} | "
            f"{T(lang,'fail')}: {report['verified_failed']} | {T(lang,'unverified')}: {report['need_review']}")
    self.lbl(w,header,12,NAVY,'white',True).pack(anchor='w',padx=18,pady=15)
    status_msg=('Không công bố điểm 1.000 khi còn nhiệm vụ chưa xác minh.' if lang=='vi' else 'A 1,000-point score is withheld when any task remains unverified.') if report['score'] is None else f"Score: {report['score']}/1000"
    self.lbl(w,status_msg,11,WARN,'white').pack(anchor='w',padx=18)
    text=tk.Text(w,wrap='word',font=('Consolas',10),relief='flat',padx=11,pady=8)
    text.pack(fill='both',expand=True,padx=13,pady=10)
    for i,x in enumerate(report['items'],1):
        status={'PASS':T(lang,'pass'),'FAIL':T(lang,'fail'),'REVIEW':T(lang,'unverified'),'ERROR':T(lang,'error')}[x['status']]
        line=f"TASK {x.get('num',i):02} — {status}\n"+(x.get('question_'+lang) or '')+'\n'+(x[lang] or '')+'\n';text.insert('end',line+'\n')
    text.configure(state='disabled')
    self.btn(w,'OK',w.destroy).pack(pady=8)
 def quit_app(self):
    if self.session and self.mode.get()=='Testing' and self.session['state']=='in_progress':
        self.finish_early();return
    if self.session and self.session['state']=='in_progress':
        if not self.preview:
            try:self.bridge.save()
            except Exception:pass
        self.persist()
    try:self.bridge.close()
    except Exception:pass
    self.root.destroy()

def launch(preview=False,initial_language='vi'):
    from .updater import check_and_update
    if check_and_update():return
    r=tk.Tk();app=MOSApp(r,preview=preview)
    if initial_language=='en':app.switch_lang('en')
    r.mainloop()
