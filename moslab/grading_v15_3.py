"""Task-scoped reference checks from eight isolated instructor answers (2026-12-02).
Only structural reference features are shipped, never full instructor documents.
"""
from zipfile import ZipFile
from pathlib import Path
import re
from .office_checks import N,q,xml,ExcelBook,norm
from .grade import result,review
from .grading_v15_1 import doc,links,on,txt,local,style_signature,STYLE_SETS,image_equal,header
from .golden_v15_3 import REFERENCES


def verdict(ok,vi,en,expected='',observed=''):
    return result(ok,vi,en,expected,observed)


def tree(node):
    """Namespace-independent drawing property tree; no text, IDs or coordinates."""
    return (local(node),tuple(sorted((k.split('}')[-1],v) for k,v in node.attrib.items())),tuple(tree(c) for c in node))


def picture_features(node):
    return tuple(tree(c) for c in node if local(c) in {'prstGeom','solidFill','ln','effectLst','effectDag','scene3d','sp3d'})


def shape_features(root):
    # DrawingML branch only; the duplicated VML fallback is not a second shape.
    result=[]
    for s in root.xpath('.//*[local-name()="wsp"]'):
        sp=next((c for c in s if local(c)=='spPr'),None)
        if sp is None:continue
        aliases=s.xpath('.//w:sdtPr/w:alias/@w:val',namespaces=N)
        align=s.xpath('.//w:pPr/w:jc/@w:val',namespaces=N)
        result.append((picture_features(sp),tuple(sorted(set(a.casefold() for a in aliases))),tuple(sorted(set(align)))))
    return tuple(result)


def cover_node(root):
    for s in root.xpath('./w:body/w:sdt',namespaces=N):
        v=s.xpath('./w:sdtPr/w:docPartObj/w:docPartGallery/@w:val',namespaces=N)
        if any(re.sub(r'[^a-z]','',x.casefold()) in ('coverpg','coverpage','coverpages','cover') for x in v):return s
    return None


def controls(root):
    result={}
    for s in root.xpath('.//w:sdt',namespaces=N):
        a=s.xpath('./w:sdtPr/w:alias/@w:val',namespaces=N)
        if a:result.setdefault(a[0].casefold(),set()).add(norm(txt(s)))
    return result


def headers(z,root,even=False):
    """Return effective header parts (not inactive empty even-page references)."""
    sections=root.xpath('.//w:sectPr',namespaces=N);rel=links(z)
    if not sections or not on(sections[0].find(q('w','titlePg'))):return None
    odd_even=on(xml(z,'word/settings.xml').find(q('w','evenAndOddHeaders')))
    active={};parts=[]
    for i,s in enumerate(sections):
        for h in s.findall(q('w','headerReference')):active[h.get(q('w','type'),'default')]=rel.get(h.get(q('r','id')))
        if i==0 and active.get('first'):
            first=xml(z,active['first'])
            if txt(first).strip() or first.xpath('.//w:drawing|.//w:pict|.//w:fldChar|.//w:fldSimple|.//w:tbl',namespaces=N):return None
        types=['even'] if even and odd_even else ['default']
        if not even and odd_even:types.append('even')
        for kind in types:
            part=active.get(kind)
            if not part or part not in z.namelist():return None
            parts.append(xml(z,part))
    return parts


def integral_features(root):
    # Actual Office sample: full-width one-row two-cell accent2 table, title in right cell.
    tables=root.xpath('./w:tbl',namespaces=N)
    if len(tables)!=1:return False
    t=tables[0];rows=t.xpath('./w:tr',namespaces=N)
    if len(rows)!=1:return False
    cells=rows[0].xpath('./w:tc',namespaces=N)
    if len(cells)!=2 or txt(cells[0]).strip():return False
    return bool(t.xpath('./w:tblPr/w:tblW[@w:type="pct" and @w:w="5000"]',namespaces=N) and t.xpath('./w:tblPr/w:shd[@w:themeFill="accent2"]',namespaces=N) and cells[1].xpath('.//w:jc[@w:val="right"]',namespaces=N) and cells[1].xpath('.//w:sdtPr/w:alias[@w:val="Title"]',namespaces=N) and cells[1].xpath('.//w:color[@w:val="FFFFFF" or @w:themeColor="background1" or @w:themeColor="light1"]',namespaces=N) and set(controls(t))=={'title'})


def style_check(z,b,identity):
    now=style_signature(z);old=style_signature(b); expected=REFERENCES[identity]['styles']
    # Only properties changed by applying this preset to this project, not body content.
    keys=expected.keys();matched=sum(now.get(k)==v for k,v in expected.items())
    ok=matched==len(keys) and now!=old
    return verdict(ok,f'Đối chiếu {STYLE_SETS[identity]}: {matched}/{len(keys)} thuộc tính định dạng khớp mẫu Word thực tế.',f'{STYLE_SETS[identity]}: {matched}/{len(keys)} distinguishing properties match.',STYLE_SETS[identity],str(matched))


def picture_check(z,b,identity):
    def pics(z):
        rel=links(z);out=[]
        for p in doc(z).xpath('.//*[local-name()="pic"]'):
            sp=next((c for c in p if local(c)=='spPr'),None)
            ids=p.xpath('.//a:blip/@r:embed',namespaces=N)
            if sp is not None and len(ids)==1 and rel.get(ids[0]) in z.namelist():out.append((z.read(rel[ids[0]]),sp))
        return out
    originals=pics(b);now=pics(z)
    if len(originals)!=1:return review('Đề gốc không xác định duy nhất hình ảnh.','Starter picture ambiguous.')
    targets=[sp for data,sp in now if image_equal(data,originals[0][0])]
    ok=len(targets)==1 and picture_features(targets[0])==REFERENCES[identity]['picture']
    return verdict(ok,'Kiểm tra đúng ảnh và bộ hiệu ứng Relaxed Perspective, White (viền, bóng, phối cảnh 3D).','Target picture and Relaxed Perspective, White properties checked.')


def excel_check(path,base):
    a=ExcelBook(path);b=ExcelBook(base)
    try:
        if not a.sheet('Vacation') or not b.sheet('Vacation'):return verdict(False,'Thiếu trang Vacation.','Vacation sheet missing.')
        def target(book):
            return all(book.text(book.cell('Vacation',c))==v for c,v in [('B25','Package Code'),('E25','ID')])
        if not target(b):return review('Đề gốc không có tiêu đề tại B25/E25.','Starter headers missing.')
        if not target(a):return verdict(False,'Thiếu tiêu đề Package Code hoặc ID.','Required headers missing.')
        def parse(f,delta=0):
            f=re.sub(r'\s+','',f or '').upper().removeprefix('=')
            f=f.replace("'VACATION'!",'').replace('VACATION!','')
            m=re.fullmatch(r'(?:LEFT\(\$?B(\$?)(\d+),3\)|MID\(\$?B(\$?)(\d+),1,3\))',f)
            if not m:return None
            fixed,r=(m[1],m[2]) if m[2] else (m[3],m[4]);return int(r)+(0 if fixed else delta)
        shared={}
        for c in a.sheet('Vacation')[0].xpath('.//x:sheetData/x:row/x:c[x:f]',namespaces=N):
            f=c.find(q('x','f'))
            if f.get('t')=='shared' and f.text:shared[f.get('si')]=(c.get('r'),f.get('ref',''),f.text)
        ok=[]
        for r in range(26,31):
            source=b.text(b.cell('Vacation',f'B{r}')); actual=a.text(a.cell('Vacation',f'B{r}'));cell=a.cell('Vacation',f'E{r}'); f=cell.find(q('x','f')) if cell is not None else None
            if f is None or source!=actual or source is None:continue
            rr=parse(f.text)
            if not f.text and f.get('t')=='shared' and f.get('si') in shared:
                ref,span,formula=shared[f.get('si')];m=re.fullmatch(r'E(\d+):E(\d+)',span)
                if m and int(m[1])<=r<=int(m[2]) and ref=='E'+m[1]:rr=parse(formula,r-int(m[1]))
            # Formula itself establishes result; cached values are optional (Excel recalculates).
            if rr==r:ok.append(r)
        return verdict(len(ok)==5,f'Vacation: {len(ok)}/5 công thức đúng ở E26:E30 (LEFT hoặc MID tương đương).','Vacation: correct formulas in E26:E30.', '5',str(len(ok)))
    finally:a.close();b.close()


def check(path,base,identity,bridge=None):
    if identity not in REFERENCES:return None
    if identity=='X365_B2_P4_T3':return excel_check(path,base)
    with ZipFile(path) as z,ZipFile(base) as b:
        root=doc(z)
        if identity in STYLE_SETS:return style_check(z,b,identity)
        if identity=='W365_B3_P3_T4':return picture_check(z,b,identity)
        if identity=='W365_B3_P5_T5':
            s=cover_node(root)
            if s is None:return verdict(False,'Chưa chèn trang bìa.','Cover page missing.')
            c=controls(s);fields=c.get('title',c.get('document title'))=={'Gourmet Fudge'} and c.get('company',c.get('company name'))=={'TOCKIST'} and not any('address' in k for k in c)
            # Compare the actual preset's three DrawingML shapes; other body tasks ignored.
            ok=fields and shape_features(s)==REFERENCES[identity]['shapes']
            return verdict(ok,'Kiểm tra bố cục Banded, Document Title, Company Name và đã xóa Company address.','Banded cover layout and required controls checked.')
        if identity=='W365_B3_P5_T6':
            parts=headers(z,root,even=True)
            ok=bool(parts) and all(shape_features(h)==REFERENCES[identity]['shapes'] and set(controls(h))=={'title'} for h in parts)
            return verdict(ok,'Kiểm tra mẫu Facet (Even Page) và trang đầu không Header; không ép bật Different Odd & Even Pages nếu Word lưu mẫu ở Header mặc định.','Facet layout and blank first-page header checked.')
        if identity=='W365_B1_P1_T1':
            parts=headers(z,root)
            if parts and all(integral_features(h) for h in parts):return verdict(True,'Header Integral khớp mẫu Word thực tế, ngoại trừ trang 1.','Integral header matches actual Word sample; first page excluded.')
            # Existing semantic fallback handles alternate Word serialization.
            return header(z,root,'Integral')
    return None
