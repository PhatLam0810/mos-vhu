"""Target-specific fixes. No generic REVIEW->PASS/FAIL conversion.
Office preset references are generated from a private copy, never the student's file.
"""
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
from .office_checks import N,q,xml,norm,ExcelBook
from .grade import result,review
import hashlib,io,posixpath,re,os,tempfile,shutil
from functools import lru_cache

STYLE_SETS={'W365_B1_P4_T1':'Lines (Stylish)','W365_B2_P7_T1':'Centered','W365_B3_P1_T1':'Lines (Simple)'}
ASSETS={'W365_B1_P4_T5':('W365_B1','map.jpg','Where to find us',None), 'W365_B3_P6_T3':('W365_B3','mountain.jpg',None,None),'W365_B2_P3_T4':('W365_B2','capsule.glb','Product Details',None),'W365_B2_P5_T5':('W365_B2','Triceratops.glb','Favorite Dinosaurs',None)}
WIDTHS={'X365_B1_P1_T2':('Class hours',2,7,12),'X365_B2_P4_T4':('Goods',3,6,13)}
REL=N['r']; W=N['w']; W14='http://schemas.microsoft.com/office/word/2010/wordml'; W15='http://schemas.microsoft.com/office/word/2012/wordml'
def local(el):return E.QName(el).localname
def txt(el):return ''.join(el.xpath('.//w:t/text()',namespaces=N))
def pf(ok,vi,en,expected='',observed=''):return result(ok,vi,en,expected,observed)
def fail(vi,en):return pf(False,vi,en)
def unknown(vi,en):return review(vi,en)
def paras(root):return root.xpath('./w:body/w:p',namespaces=N)
def on(el):return el is not None and el.get(q('w','val'),'1').lower() not in ('0','false','off')
def doc(z):return xml(z,'word/document.xml')
def links(z,part='word/document.xml'):
    rel=posixpath.join(posixpath.dirname(part),'_rels',posixpath.basename(part)+'.rels')
    if rel not in z.namelist():return {}
    return {r.get('Id'):(r.get('Target').lstrip('/') if r.get('Target','').startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(part),r.get('Target','')))) for r in xml(z,rel) if r.get('TargetMode')!='External'}

def resolved(z,root):
    # Original comment ID can be renumbered by Word; anchor AND text identify it.
    ps=paras(root); target=next((i for i,p in enumerate(ps) if txt(p).strip().casefold()=='evaluate and supervise the program'),None)
    if target is None:return fail('Không tìm thấy mục Evaluate and Supervise the Program.','Target section is missing.')
    scope=[]
    for p in ps[target+1:]:
        if 'programs in other universities' in txt(p).casefold():break
        scope.extend(p.xpath('.//w:commentRangeStart/@w:id | .//w:commentReference/@w:id',namespaces=N))
    if 'word/comments.xml' not in z.namelist():return fail('Nhận xét đã bị xóa, không phải Resolve.','Comment is deleted, not resolved.')
    cs=xml(z,'word/comments.xml')
    matching=[c for c in cs if c.get(q('w','id')) in scope and norm(txt(c)).casefold()=='should universities pay attention to other aspects?']
    if len(matching)!=1:return fail('Không còn đúng nhận xét cần Resolve tại mục yêu cầu.','Target comment is missing or ambiguous.')
    ids=matching[0].xpath('.//w:p/@*[local-name()="paraId"]',namespaces=N)
    if 'word/commentsExtended.xml' not in z.namelist():return fail('Nhận xét chưa được Resolve (không có cờ Done).','Target comment is not resolved.')
    ext=xml(z,'word/commentsExtended.xml'); matching=[x for x in ext if x.get('{'+W15+'}paraId') in ids]
    if not matching:return fail('Nhận xét chưa có trạng thái Resolved.','No resolved state for target comment.')
    done=any(x.get('{'+W15+'}done','0').lower() in ('1','true','on') for x in matching)
    return pf(done,'Nhận xét đúng mục '+('đã Resolve.' if done else 'chưa Resolve.'),'Target comment '+('resolved.' if done else 'not resolved.'),'Resolved',str(done))

def content_signature(root):
    # Shape/table/content-control structure of an Office building block, excluding text,
    # field results, drawing IDs and save-dependent metadata.
    keep={'tbl','tr','tc','sdt','docPartGallery','alias','pStyle','rStyle','jc','pBdr','top','bottom','left','right','prstGeom','shape','anchor','inline','positionH','positionV','align','wrapNone','wrapSquare','wrapTight','txbxContent','fldSimple','instrText'}
    vals=[]
    for x in root.iter():
        n=local(x)
        if n not in keep:continue
        v=x.get(q('w','val')) or x.get('prst') or x.get('relativeFrom') or ''
        if n=='instrText':v=norm(x.text).split(' ')[0].upper()
        if n=='align':v=x.text or ''
        vals.append((n,v.casefold()))
    return tuple(vals)

@lru_cache(maxsize=8)
def builtin_blocks(name,category):
    if os.name!='nt':return ()
    # Only Office's installed built-ins, not user-supplied building blocks.
    paths=[]
    for key in ('ProgramFiles','ProgramFiles(x86)'):
        base=Path(os.environ.get(key,'C:/Program Files'))/'Microsoft Office'
        if base.exists():
            for pattern in ('root/Office*/Document Parts/**/Built-In Building Blocks.dotx','Office*/Document Parts/**/Built-In Building Blocks.dotx','root/Office*/Document Parts/**/Building Blocks.dotx','Office*/Document Parts/**/Building Blocks.dotx'):
                paths.extend(base.glob(pattern))
    sigs=[]
    for path in paths:
        try:
            with ZipFile(path) as z:
                root=xml(z,'word/glossary/document.xml')
                for p in root.xpath('.//w:docPart',namespaces=N):
                    names=p.xpath('./w:docPartPr/w:name/@w:val',namespaces=N)
                    galleries=p.xpath('./w:docPartPr/w:category/w:gallery/@w:val',namespaces=N)
                    if not names or names[0].casefold()!=name.casefold() or not any(gallery_matches(g,category) for g in galleries):continue
                    body=p.find(q('w','docPartBody'))
                    if body is not None:sigs.append(content_signature(body))
        except (OSError,KeyError,ValueError,E.XMLSyntaxError):continue
    return tuple(sigs)

def gallery_matches(value,category):
    v=re.sub(r'[^a-z]','',value.casefold())
    return v in {'header':{'hdr','header','headers'},'cover':{'coverpg','coverpage','coverpages','cover'}}.get(category,{category})

def block_matches(root,name,category):
    # Named preset metadata, if present. Generic 'Headers' gallery alone is not sufficient.
    labels=root.xpath('.//w:sdtPr/w:alias/@w:val | .//w:sdtPr/w:tag/@w:val | .//w:docPartPr/w:name/@w:val',namespaces=N)
    if any(norm(v).casefold()==name.casefold() for v in labels):return True
    sig=content_signature(root); refs=builtin_blocks(name,category)
    if refs and sig in refs and len(sig)>=4:return True
    # Word can remove the gallery wrapper, rewrite style IDs or replace field
    # placeholders when inserting a building block. Compare the inner layout too.
    def inner(seq):return tuple((n,v) for n,v in seq if n not in {'sdt','docPartGallery','alias','pStyle','rStyle'})
    if refs and len(inner(sig))>=4 and any(inner(sig)==inner(ref) for ref in refs):return True
    if refs:return False
    return None

def header(z,root,name,even=False):
    sects=root.xpath('.//w:sectPr',namespaces=N);rels=links(z)
    if not sects or not on(sects[0].find(q('w','titlePg'))):return fail('Chưa bật Different First Page.','Different First Page is not enabled.')
    # Follow header references, including inherited refs for later sections.
    active={}; relevant=[]
    settings=xml(z,'word/settings.xml');odd_even=on(settings.find(q('w','evenAndOddHeaders')))
    for i,s in enumerate(sects):
        for h in s.findall(q('w','headerReference')):active[h.get(q('w','type'),'default')]=rels.get(h.get(q('r','id')))
        if i==0 and active.get('first'):
            first=xml(z,active['first'])
            if txt(first).strip() or first.xpath('.//w:drawing|.//w:pict|.//w:fldChar|.//w:fldSimple',namespaces=N):return fail('Trang đầu vẫn còn nội dung Header.','First page header is not empty.')
        part=active.get('even' if even else 'default')
        if not part or part not in z.namelist():return fail('Chưa có Header đúng loại cho các trang yêu cầu.','Required header is missing.')
        relevant.append(xml(z,part))
        if not even and odd_even:
            extra=active.get('even')
            if not extra or extra not in z.namelist():return fail('Trang chẵn chưa có Header Integral.','Even pages lack the required header.')
            relevant.append(xml(z,extra))
    if even:
        settings=xml(z,'word/settings.xml')
        if not on(settings.find(q('w','evenAndOddHeaders'))):return fail('Chưa bật đầu trang chẵn/lẻ.','Different odd/even headers not enabled.')
    outcomes=[block_matches(r,name,'header') for r in relevant]
    if name=='Integral':
        from .integral_v15_2 import integral_layout
        outcomes=[True if v is True or integral_layout(r,z,sects[0]) else v for r,v in zip(relevant,outcomes)]
    if all(v is True for v in outcomes):return pf(True,f'Header {name} đúng, trang đầu không có Header.',f'{name} header correct; first page excluded.')
    if any(v is False for v in outcomes):return fail(f'Header không khớp mẫu {name}.',f'Header does not match {name}.')
    return unknown(f'Đã có Header và Different First Page; chưa đọc được mẫu {name} từ Office cài đặt.',f'Header exists; installed {name} reference unavailable.')

def image_equal(a,b):
    if a==b:return True
    try:
        from PIL import Image,ImageOps,ImageChops,ImageStat
        def load(x):
            im=ImageOps.exif_transpose(Image.open(io.BytesIO(x))).convert('RGB');return im,im.resize((96,96),Image.Resampling.LANCZOS)
        i,x=load(a);j,y=load(b)
        if abs(i.width/i.height-j.width/j.height)>0.025*max(i.width/i.height,j.width/j.height):return False
        d=ImageStat.Stat(ImageChops.difference(x,y));return sum(d.mean)/3<3.0 and max(d.rms)<9
    except (ImportError,OSError,ValueError):return False

def asset(z,root,base,spec):
    pack,name,heading,_=spec; ref=Path(base).parents[1]/'support'/pack/name
    if not ref.is_file():return unknown('Thiếu tài nguyên gốc '+name,'Missing original resource '+name)
    data=ref.read_bytes(); ps=paras(root); rels=links(z); model=name.endswith('.glb')
    if heading:
        starts=[i for i,p in enumerate(ps) if norm(txt(p)).casefold()==norm(heading).casefold()]
        if len(starts)!=1:return fail('Không tìm thấy mục đích '+heading,'Target section not found.')
        start=starts[0]+1
        # Map must occupy the blank paragraph immediately after heading. Models
        # are in the named section; no match from another section is credited.
        if name=='map.jpg':scope=ps[start:start+2]
        else:
            end=next((i for i in range(start,len(ps)) if ps[i].xpath('./w:pPr/w:pStyle/@w:val',namespaces=N) and any(s.lower().startswith('heading') for s in ps[i].xpath('./w:pPr/w:pStyle/@w:val',namespaces=N))),len(ps))
            scope=ps[start:end]
    else:
        nonempty=[i for i,p in enumerate(ps) if txt(p).strip()];scope=ps[nonempty[1]+1:nonempty[2]] if len(nonempty)>2 else []
    for p in scope:
        if name=='map.jpg' and txt(p).strip():continue
        for node in p.xpath('.//*[local-name()="inline" or local-name()="anchor"]'):
            if model and local(node)!='inline':continue
            for el in node.iter():
                for k,v in el.attrib.items():
                    if not k.startswith('{'+REL+'}') or v not in rels:continue
                    part=rels[v]
                    if part not in z.namelist():continue
                    if model and (not part.lower().endswith('.glb') or z.read(part)!=data):continue
                    if not model and (not part.startswith('word/media/') or not image_equal(data,z.read(part))):continue
                    return pf(True,f'Đã chèn đúng {name} tại vị trí yêu cầu.',f'Correct {name} inserted at the target position.',name,part)
    return fail(f'Chưa tìm thấy đúng {name} tại vị trí yêu cầu'+(' (In Line with Text).' if model else '.'),f'Correct {name} not found at target position.')

def style_signature(z):
    root=xml(z,'word/styles.xml'); out={}
    def flatten(el,prefix):
        key=prefix+'/'+local(el)
        out[key]=tuple(sorted((localname(k),v) for k,v in el.attrib.items() if not localname(k).lower().startswith('rsid')))
        for c in el:flatten(c,key)
    def localname(k):return k.split('}')[-1]
    for s in root.findall(q('w','style')):
        sid=s.get(q('w','styleId'),'')
        if sid.lower() not in {'normal','title','subtitle','heading1','heading2','heading3','heading4','heading5','heading6','heading7','heading8','heading9','intenseemphasis','emphasis','strong','quote','intensequote'}:continue
        for p in s:
            if local(p) in ('pPr','rPr','basedOn','next'):flatten(p,sid)
    return out

@lru_cache(maxsize=12)
def style_reference(base,name,mtime):
    # Run against a temporary clone of the master in an isolated Office process.
    # ApplyQuickStyleSet2 is documented by Microsoft. Never change student doc.
    if os.name!='nt':return None
    app=None;d=None
    try:
        import win32com.client
        with tempfile.TemporaryDirectory(prefix='MOSStyle_') as td:
            copy=Path(td)/'reference.docx';shutil.copy2(base,copy)
            app=win32com.client.DispatchEx('Word.Application');app.Visible=False;app.DisplayAlerts=0;app.AutomationSecurity=3
            d=app.Documents.Open(str(copy),ReadOnly=False,AddToRecentFiles=False)
            from .integral_v15_2 import quickstyle_paths
            options=[name]+[str(p) for p in quickstyle_paths(name)]
            applied=False
            for option in options:
                try:d.ApplyQuickStyleSet2(option);applied=True;break
                except Exception:continue
            if not applied:return None
            d.Save();d.Close(0);d=None
            with ZipFile(copy) as z:return style_signature(z)
    except Exception:return None
    finally:
        if d is not None:
            try:d.Close(0)
            except Exception:pass
        if app is not None:
            try:app.Quit(0)
            except Exception:pass

def compare_style(now,old,expected,name):
    if now==old:return fail('Bộ định dạng vẫn giống đề gốc.','Style definitions have not changed.')
    if expected is None:return unknown(f'Chưa tạo được mẫu {name} từ Microsoft Word trên máy này.',f'Cannot create installed Word reference for {name}.')
    keys={k for k in set(old)|set(expected) if old.get(k)!=expected.get(k)}
    if len(keys)<3:return unknown('Mẫu Style Set không đủ khác biệt với đề gốc để xác nhận.', 'Style set reference has insufficient distinguishing properties.')
    ok=all(now.get(k)==expected.get(k) for k in keys)
    return pf(ok,f'Đối chiếu {name}: {sum(now.get(k)==expected.get(k) for k in keys)}/{len(keys)} thuộc tính khác biệt khớp.',f'{name}: compared changed style properties.',name,str(ok))

def style_set(z,b,base,name):
    now=style_signature(z);old=style_signature(b)
    if now==old:return compare_style(now,old,None,name)
    expected=style_reference(str(Path(base).resolve()),name,Path(base).stat().st_mtime_ns)
    if expected is not None:
        return compare_style(now,old,expected,name)
    # If COM cannot apply the display name, read the installed official DOTX
    # and match its distinguishing paragraph/run style properties directly.
    from .integral_v15_2 import quickstyle_paths
    for template in quickstyle_paths(name):
        try:
            with ZipFile(template) as ref:target=style_signature(ref)
            if template_style_matches(now,old,target):
                return pf(True,f'Đã đối chiếu các thuộc tính khác biệt của {name} từ mẫu QuickStyles cài sẵn.',f'{name}: matched distinctive installed QuickStyles properties.')
        except (OSError,KeyError,ValueError,E.XMLSyntaxError):continue
    return compare_style(now,old,None,name)

def template_style_matches(now,old,target):
    # Only use explicit, meaningful style properties which differ from the starter.
    # Never credit a generic formatting change or a single matched field.
    properties={'sz','szCs','rFonts','b','i','color','jc','spacing','ind','pBdr','top','bottom','left','right','between','keepNext','keepLines','caps','smallCaps'}
    keys={k for k,v in target.items() if k.split('/')[-1] in properties and v and old.get(k)!=v}
    return len(keys)>=3 and len({k.split('/')[0] for k in keys})>=2 and all(now.get(k)==target[k] for k in keys)


def intensity(z,root,b):
    target='This event will take place on January 16th'
    ps=[p for p in paras(root) if txt(p).startswith(target)]
    if len(ps)!=1:return fail('Không tìm thấy đoạn văn dưới ảnh.','Target paragraph missing.')
    styles=xml(z,'word/styles.xml');ids=set()
    for s in styles.findall(q('w','style')):
        n=s.find(q('w','name')); val=n.get(q('w','val'),'') if n is not None else ''
        if re.sub(r'\s','',val).casefold()=='intenseemphasis' or s.get(q('w','styleId'),'').casefold()=='intenseemphasis':ids.add(s.get(q('w','styleId')))
    runs=[r for r in ps[0].xpath('.//w:r',namespaces=N) if txt(r).strip()]
    ok=bool(runs) and all(any(v in ids for v in r.xpath('./w:rPr/w:rStyle/@w:val',namespaces=N)) for r in runs)
    return pf(ok,'Đoạn văn dưới ảnh '+('đã có' if ok else 'chưa có')+' Intense Emphasis.','Target paragraph character style checked.')

def page_border(z,root):
    sects=root.xpath('.//w:sectPr',namespaces=N)
    ok=bool(sects)
    for s in sects:
        p=s.find(q('w','pgBorders'))
        if p is None or p.get(q('w','display'),'allPages')!='allPages':ok=False;continue
        for name in ('top','left','bottom','right'):
            x=p.find(q('w',name))
            if x is None or x.get(q('w','val'))!='single' or x.get(q('w','sz'))!='24' or x.get(q('w','themeColor'))!='accent1':ok=False
    return pf(ok,'Kiểm tra Box, Blue Accent 1, 3 pt, toàn bộ tài liệu.','Box, Accent 1, 3 pt, all pages checked.')

def star(root,base,with_text):
    for node in root.xpath('.//*[local-name()="anchor"]'):
        if not node.xpath('.//*[local-name()="prstGeom" and @prst="star8"]'):continue
        if with_text:
            if norm(txt(node))=='Star':return pf(True,'Đã nhập Star vào ngôi sao 8 cánh.','Star text in eight-point star.')
            continue
        extent=node.xpath('./*[local-name()="extent"]');h=node.xpath('./*[local-name()="positionH"]/*[local-name()="align"]/text()');v=node.xpath('./*[local-name()="positionV"]/*[local-name()="align"]/text()')
        if extent and all(abs(int(extent[0].get(k,'0'))-914400)<18000 for k in ('cx','cy')) and h==['left'] and v==['top']:return pf(True,'Ngôi sao 8 cánh 1×1 inch ở góc trên trái.','Eight-point star 1x1 inch, top left.')
    return fail('Chưa có ngôi sao đúng yêu cầu.','Required star not found.')

def width_check(path,sheet,first,last,w,bridge):
    if bridge is not None and getattr(bridge,'subject',None)=='Excel' and getattr(bridge,'doc',None) is not None:
        try:
            sh=bridge.doc.Worksheets(sheet);vals=[float(sh.Columns(i).ColumnWidth) for i in range(first,last+1)]
            return pf(all(abs(v-w)<0.06 for v in vals),f'Độ rộng cột Excel: {vals}; yêu cầu {w}.',f'Excel ColumnWidth: {vals}; expected {w}.')
        except Exception:pass
    a=ExcelBook(path)
    try:
        sh=a.sheet(sheet)
        if sh is None:return fail('Không tìm thấy trang tính.','Worksheet missing.')
        vals=[]
        for i in range(first,last+1):
            matches=[c for c in sh[0].xpath('.//x:cols/x:col',namespaces=N) if int(c.get('min','0'))<=i<=int(c.get('max','0')) and c.get('width')]
            vals.append(float(matches[-1].get('width')) if matches else None)
        # Stored width includes Excel's cell-padding; 12 UI characters may be 12.7109375 in OOXML.
        return pf(all(v is not None and (abs(v-w)<.06 or abs(v-w-5/7)<.06) for v in vals),f'Độ rộng cột lưu trong tệp: {vals}; yêu cầu {w}.',f'Saved widths: {vals}; expected {w}.')
    finally:a.close()

def delete_j(path,base):
    a=ExcelBook(path);b=ExcelBook(base)
    try:
        from .grading_v14 import _xcell
        # J is inside Table1 A3:J33; the separate L:M table must move left by one.
        t=[x.get('ref') for x in a.tables('Event')];old=[x.get('ref') for x in b.tables('Event')]
        ok='A3:I33' in t and 'K3:L8' in t and all(_xcell(a,'Event',f'L{r}')==_xcell(b,'Event',f'M{r}') for r in range(3,9))
        return pf(ok,'Kiểm tra xóa cột J và bảng bên phải dịch trái đúng một cột.','Column J deletion and right table shift checked.',str(old),str(t))
    finally:a.close();b.close()

def check(path,base,identity,bridge=None):
    if identity in WIDTHS:return width_check(path,*WIDTHS[identity],bridge)
    if identity=='X365_B3_P6_T2':return delete_j(path,base)
    if identity=='X365_B2_P4_T3':return unknown('Lỗi dữ liệu đề: trang Vacation chỉ có Country và Resort Name, không có ID hoặc Package Code. Cần đề gốc đúng.', 'Starter data defect: Vacation lacks ID and Package Code columns.')
    ids=set(STYLE_SETS)|set(ASSETS)|{'W365_B1_P1_T1','W365_B1_P5_T5','W365_B2_P4_T4','W365_B2_P4_T1','W365_B3_P2_T3','W365_B3_P2_T4','W365_B3_P5_T6'}
    if identity not in ids:return None
    with ZipFile(path) as z,ZipFile(base) as b:
        root=doc(z)
        if identity=='W365_B1_P1_T1':return header(z,root,'Integral')
        if identity=='W365_B1_P5_T5':return resolved(z,root)
        if identity in STYLE_SETS:return style_set(z,b,base,STYLE_SETS[identity])
        if identity in ASSETS:return asset(z,root,base,ASSETS[identity])
        if identity=='W365_B2_P4_T4':return intensity(z,root,b)
        if identity=='W365_B2_P4_T1':return page_border(z,root)
        if identity in ('W365_B3_P2_T3','W365_B3_P2_T4'):return star(root,doc(b),identity.endswith('T4'))
        if identity=='W365_B3_P5_T6':return header(z,root,'Facet (Even Page)',True)
    return None

# Additional source-specific checks found in the full-bank audit.
def sidecar(path,base,name,bridge=None):
    p=Path(path);folder=p.parent
    if p.resolve()==Path(base).resolve():return fail('Chưa tạo tệp '+name,'Output file not created.')
    paths=[folder/'HoTro'/'Documents'/name,folder/'HoTro'/name,folder/name]
    # Consider the active attempt's files only; don't credit stale files from other students.
    # Save As can change the live Word document's FullName. Verify the active
    # document, not arbitrary stale files in a user's Documents directory.
    if bridge is not None and getattr(bridge,'subject',None)=='Word' and getattr(bridge,'doc',None) is not None:
        try:
            live=Path(str(bridge.doc.FullName));
            if live.name.casefold()==name.casefold() and live.is_file() and live.stat().st_mtime_ns>=p.stat().st_mtime_ns:
                paths.append(live)
        except (OSError,AttributeError):pass
        except Exception:pass
    hits=list(dict.fromkeys(x for x in paths if x.is_file()))
    if not hits:return fail('Chưa tìm thấy '+name+' trong thư mục bài làm/HoTro/Documents.','Save the required output in the attempt folder or HoTro/Documents.')
    with ZipFile(base) as b:expected=norm(' '.join(txt(p) for p in paras(doc(b))))
    for f in hits:
        try:
            if name.endswith('.txt'):
                raw=f.read_bytes();actual=None
                for enc in ('utf-8-sig','utf-16','cp1252'):
                    try:
                        t=raw.decode(enc)
                        if '\x00' not in t:actual=norm(t);break
                    except UnicodeError:continue
                if actual==expected:return pf(True,'Tệp Memo.txt có nội dung đúng.','Memo.txt content verified.')
            else:
                with ZipFile(f) as z:
                    types=xml(z,'[Content_Types].xml');template=any(x.get('PartName')=='/word/document.xml' and x.get('ContentType')=='application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml' for x in types)
                    actual=norm(' '.join(txt(p) for p in paras(doc(z))))
                    if template and actual==expected and not any('vbaProject' in n for n in z.namelist()):return pf(True,'Tệp MeetingPlan.dotx đúng định dạng và nội dung.','Macro-free Word template verified.')
        except (OSError,ValueError,KeyError,E.XMLSyntaxError):continue
    return fail('Tệp đầu ra chưa đúng định dạng hoặc nội dung đề gốc.','Output content or format incorrect.')

def smartart_order(z):
    for n in z.namelist():
        if not re.fullmatch(r'word/diagrams/data\d+\.xml',n):continue
        rt=xml(z,n);pts=rt.xpath('./*[local-name()="ptLst"]/*[local-name()="pt"]');top=[p.get('modelId') for p in pts if p.get('type')=='doc']
        if len(top)!=1:continue
        nodes={p.get('modelId'):norm(' '.join(p.xpath('.//a:t/text()',namespaces=N))) for p in pts if p.get('type','node')=='node'}
        cx=rt.xpath('./*[local-name()="cxnLst"]/*[local-name()="cxn"]');seq=sorted([(int(c.get('srcOrd','0')),nodes[c.get('destId')]) for c in cx if c.get('type','parOf')=='parOf' and c.get('srcId')==top[0] and c.get('destId') in nodes]);words=[t for _,t in seq]
        if len(words)>=2 and words[-1]=='Texture Secret' and words.count('Texture Secret')==1:return pf(True,'Texture Secret nằm ở hình cuối cùng trong SmartArt.','Texture Secret is the last SmartArt node.')
    return fail('Chưa có Texture Secret ở hình cuối SmartArt.','Texture Secret is not the last SmartArt node.')

def cover(z,root):
    for s in root.xpath('./w:body/w:sdt',namespaces=N):
        gallery=s.xpath('./w:sdtPr/w:docPartObj/w:docPartGallery/@w:val',namespaces=N)
        if not any('cover' in g.casefold() for g in gallery):continue
        controls={}
        for ctl in s.xpath('.//w:sdt',namespaces=N):
            alias=ctl.xpath('./w:sdtPr/w:alias/@w:val',namespaces=N)
            if alias:controls[alias[0].casefold()]=norm(txt(ctl))
        if controls.get('title',controls.get('document title'))!='Gourmet Fudge' or controls.get('company',controls.get('company name'))!='TOCKIST' or any('address' in k for k in controls):return fail('Trang bìa chưa có đúng Title, Company Name hoặc vẫn còn Company address.','Cover fields are not correct.')
        match=block_matches(s,'Banded','cover')
        if match is not None:return pf(match,'Kiểm tra Banded và các trường trang bìa.','Banded cover and required fields checked.')
        return unknown('Đã điền đúng các trường, cần mẫu Banded từ Office để đối chiếu chính xác.','Correct fields; installed Banded reference unavailable.')
    return fail('Chưa có trang bìa có Content Control đúng.','Required cover page not present.')

def wordart(root):
    ps=[p for p in paras(root) if txt(p).strip()=='The Ideal Moisture Content']
    if len(ps)!=1:return fail('Không thấy đúng tiêu đề.','Target heading missing.')
    def clr(node,values):
        return any(any(v.split('}')[-1]=='val' and x.casefold() in values for v,x in c.attrib.items()) for c in node.xpath('.//*[local-name()="schemeClr" or local-name()="srgbClr"]'))
    runs=[r for r in ps[0].xpath('.//w:r',namespaces=N) if txt(r).strip()]
    for r in runs:
        fills=r.xpath('.//*[local-name()="textFill"]');out=r.xpath('.//*[local-name()="textOutline"]');sh=r.xpath('.//*[local-name()="shadow" or local-name()="outerShdw"]')
        if not (any(clr(x,{'bg1','lt1','ffffff','white'}) for x in fills) and any(clr(x,{'accent2'}) for x in out) and any(clr(x,{'accent2'}) and all(v=='0' for k,v in x.attrib.items() if k.split('}')[-1]=='blurRad') for x in sh)):
            return fail('Tiêu đề chưa đủ Fill White, Outline Accent 2 và Hard Shadow Accent 2.','Heading does not have all required WordArt properties.')
    return pf(bool(runs),'Kiểm tra Fill White, Outline Accent 2 và Hard Shadow Accent 2.','Required WordArt effects checked.')

_original_check=check
def check(path,base,identity,bridge=None):
    if identity in ('W365_B2_P1_T1','W365_B2_P2_T1'):
        return sidecar(path,base,'Memo.txt' if identity=='W365_B2_P1_T1' else 'MeetingPlan.dotx',bridge)
    if identity in ('W365_B3_P5_T3','W365_B3_P5_T5','W365_B3_P6_T6','W365_B3_P3_T4'):
        with ZipFile(path) as z,ZipFile(base) as b:
            if identity=='W365_B3_P5_T3':return smartart_order(z)
            if identity=='W365_B3_P5_T5':return cover(z,doc(z))
            if identity=='W365_B3_P6_T6':return wordart(doc(z))
            def picture_effect(r):
                return [E.tostring(p,method='c14n') for p in r.xpath('.//*[local-name()="pic"]/*[local-name()="spPr"]')]
            if picture_effect(doc(z))==picture_effect(doc(b)):
                return fail('Kiểu ảnh chưa thay đổi so với đề gốc.','Picture style unchanged.')
            # Exact preset still requires a genuine Office answer or installed reference.
            return unknown('Cần mẫu DOCX thực tế Relaxed Perspective, White để phân biệt chính xác với kiểu phối cảnh khác.','Exact Relaxed Perspective, White reference needed.')
    return _original_check(path,base,identity,bridge)

def prepare_additional(path,project_id):
    """Reset two source tasks whose requested properties are already present; no master edits."""
    if project_id not in ('W365_B2_P4','X365_B1_P4'):return
    path=Path(path)
    fd,tmp=tempfile.mkstemp(dir=path.parent,suffix=path.suffix);os.close(fd)
    try:
        with ZipFile(path) as z:
            replacements={}
            if project_id=='W365_B2_P4':
                rt=doc(z)
                for node in rt.xpath('.//w:sectPr/w:pgBorders',namespaces=N):node.getparent().remove(node)
                replacements['word/document.xml']=E.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)
            else:
                for n in z.namelist():
                    if re.fullmatch(r'xl/tables/table\d+\.xml',n):
                        rt=xml(z,n);st=rt.find(q('x','tableStyleInfo'))
                        if st is not None and rt.get('name')=='Table1720' and st.get('name')=='TableStyleMedium1':
                            st.set('name','TableStyleMedium2');replacements[n]=E.tostring(rt,encoding='UTF-8',xml_declaration=True,standalone=True)
            if not replacements:raise ValueError('Expected starter attribute not found')
            with ZipFile(tmp,'w') as out:
                for info in z.infolist():out.writestr(info,replacements.get(info.filename,z.read(info.filename)))
        os.replace(tmp,path)
    finally:Path(tmp).unlink(missing_ok=True)
