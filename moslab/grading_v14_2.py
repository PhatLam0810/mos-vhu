"""MOS VHU V14.2 — Task-specific checks from 24 instructor screenshots.
Conservative: PASS only when saved Office structure proves the requested outcome.
A video frame identifies the target, not a substitute for verifying a DOCX/XLSX.
No old question bank/rules are reintroduced.
"""
from pathlib import Path
from zipfile import ZipFile
from collections import Counter
from lxml import etree
import re, hashlib
from .grade import result, review
from .office_checks import ExcelBook, N, q, xml

TARGETS = {
 'W365_B1_P1_T4':'numbering_best_sellers',
 'W365_B1_P1_T5':'smartart_soft_round',
 'W365_B1_P3_T1':'header_blue_shadow',
 'W365_B1_P3_T2':'bullet_25b8',
 'W365_B1_P4_T1':'style_lines_stylish',
 'W365_B1_P6_T4':'scroll_horizontal',
 'W365_B1_P6_T5':'picture_border_blue',
 'W365_B2_P3_T4':'capsule_3d_inline',
 'W365_B2_P4_T4':'intense_emphasis_near_picture',
 'W365_B2_P5_T2':'copy_format_children',
 'W365_B2_P5_T6':'pencil_sketch',
 'W365_B2_P7_T1':'style_centered',
 'W365_B3_P1_T1':'style_lines_simple',
 'W365_B3_P1_T3':'picture_bullet_taco',
 'W365_B3_P1_T5':'delete_third_section2',
 'W365_B3_P3_T3':'move_picture_five_steps',
 'W365_B3_P3_T4':'picture_relaxed_perspective',
 'W365_B3_P3_T6':'remove_personal_information',
 'W365_B3_P5_T2':'vertical_box_smartart',
 'W365_B3_P5_T4':'smartart_intense_effect',
 'W365_B3_P5_T6':'facet_even_header',
 'W365_B3_P6_T6':'wordart_orange_shadow',
 'X365_B1_P4_T6':'chart_color_palette2',
 'X365_B2_P6_T1':'merge_downtown_data',
}
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
def yes(msg,expected,observed):
    return result(True,msg,msg,str(expected),str(observed))
def no(msg,expected,observed):
    return result(False,msg,msg,str(expected),str(observed))
def unsure(msg):
    return review(msg,msg)
def txt(p):
    return ''.join(p.xpath('.//w:t/text()',namespaces=N))
def docpars(rt):
    return rt.xpath('.//w:body/w:p',namespaces=N)
def para(rt,phrase):
    return [p for p in docpars(rt) if phrase.casefold() in txt(p).casefold()]
def exact_para(rt, phrase):
    return [p for p in rt.xpath('.//w:body//w:p',namespaces=N)
            if txt(p).strip().casefold()==phrase.casefold()]
def canon(el):
    if el is None:return b''
    return etree.tostring(el,method='c14n')
def main(z):return xml(z,'word/document.xml')
def w_styles(z):
    return xml(z,'word/styles.xml') if 'word/styles.xml' in z.namelist() else None
def w_nums(z):
    return xml(z,'word/numbering.xml') if 'word/numbering.xml' in z.namelist() else None
def part_names(z,prefix):
    return sorted(n for n in z.namelist() if n.startswith(prefix) and n.endswith('.xml'))
def outer(o):return etree.QName(o).localname
def para_num(p):
    n=p.xpath('./w:pPr/w:numPr/w:numId/@w:val',namespaces=N)
    return n[0] if n else None
def count_new(z,base,matcher):
    def list_items(z):
        return [(n,hashlib.sha256(z.read(n)).hexdigest()) for n in z.namelist() if matcher(n)]
    return list_items(z),list_items(base)
def equivalent_text(p,q):
    return txt(p)==txt(q)

def num_start(z,num_id):
    root=w_nums(z)
    if root is None or num_id is None:return None
    x=root.xpath('./w:num[@w:numId=$v]',namespaces=N,v=str(num_id))
    if len(x)!=1:return None
    start=x[0].xpath('./w:lvlOverride[@w:ilvl="0"]/w:startOverride/@w:val',namespaces=N)
    if start:return int(start[0])
    abstract=x[0].xpath('./w:abstractNumId/@w:val',namespaces=N)
    if not abstract:return None
    start=root.xpath('./w:abstractNum[@w:abstractNumId=$v]/w:lvl[@w:ilvl="0"]/w:start/@w:val',namespaces=N,v=abstract[0])
    return int(start[0]) if start else 1

def _gold_compare(path,base,task,reason):
    # The student app must never trust an unsigned local "teacher answer".
    # A student could otherwise replace a local exemplar to force PASS.
    # Only a future signed/server-validated reference should grade this preset.
    return unsure(reason+' Cần đối chiếu bằng đáp án Word 365 được giảng viên nghiệm thu và xác thực ở phía máy chủ.')

def _word(path,base,kind,task):
  with ZipFile(path) as z,ZipFile(base) as b:
    now=main(z);old=main(b)
    if kind=='numbering_best_sellers':
        names=('Blueberry & streusel','Apple','Whole wheat & banana','Corn, bacon & cheddar','Socola','Cream')
        ps=[exact_para(now,v) for v in names];bs=[exact_para(old,v) for v in names]
        if any(len(x)!=1 for x in ps+bs):return unsure('Không định vị đủ sáu mục của Best Sellers.')
        ids=[para_num(x[0]) for x in ps]
        oldids=[para_num(x[0]) for x in bs]
        if any(x is None for x in ids):return no('Danh sách Best Sellers thiếu đánh số.', 'Sáu mục 1–6',ids)
        # Two valid Word implementations: shared numbering instance, or 2nd
        # separate list restarted at 4 by a startOverride.
        continuous=(len(set(ids))==1 and num_start(z,ids[0])==1)
        restarted=(len(set(ids[:3]))==1 and len(set(ids[3:]))==1 and
                   num_start(z,ids[0])==1 and num_start(z,ids[3])==4)
        if ids==oldids and all(num_start(z,i)==num_start(b,i) for i in set(ids)):
            return no('Đề gốc chưa có đánh số liên tục từ 1 đến 6.','1,2,3,4,5,6',ids)
        if not continuous and not restarted:
            return no('Danh sách ở cột hai chưa tiếp tục từ số 4.', '1–6',[(v,num_start(z,v)) for v in ids])
        return yes('Sáu mục Best Sellers được nối chuỗi đánh số 1–6 đúng thứ tự.','1–6',ids)
    if kind=='smartart_soft_round':
        name='word/diagrams/drawing1.xml'
        if name not in z.namelist():return no('Không tìm thấy SmartArt Key Clients.','bevel softRound','none')
        d=xml(z,name);bevel=d.xpath('.//*[local-name()="bevelT" or local-name()="bevelB"]')
        matches=[v.get('prst','') for v in bevel]
        orig=xml(b,name) if name in b.namelist() else None
        prior=[v.get('prst','') for v in orig.xpath('.//*[local-name()="bevelT" or local-name()="bevelB"]')] if orig is not None else []
        if matches and any(v.casefold() in ('softRound','softround') for v in matches) and matches!=prior:
            return yes('Đã có Bevel Soft Round mới trên SmartArt.','softRound',matches[:12])
        if matches==prior:return no('SmartArt chưa có thay đổi Bevel theo đề.', 'Soft Round Bevel',matches[:8])
        return unsure('Có thay đổi hiệu ứng SmartArt nhưng chưa xác định chính xác preset Soft Round Bevel.')
    if kind=='header_blue_shadow':
        def signature(zip_):
            found=[]
            for name in part_names(zip_,'word/header'):
                rt=xml(zip_,name)
                for run in rt.xpath('.//w:r',namespaces=N):
                    rp=run.find('./w:rPr',namespaces=N)
                    if rp is None:continue
                    fill=rp.xpath('.//*[local-name()="textFill"]//*[local-name()="schemeClr"]',namespaces=N)
                    shadow=rp.xpath('.//*[local-name()="shadow" or local-name()="outerShdw" or local-name()="innerShdw"]')
                    if fill or shadow:found.append((txt(run),[x.get('val') for x in fill],bool(shadow)))
            return found
        nowinfo=signature(z);before=signature(b)
        valid=any('accent1' in colors and shadow for t,colors,shadow in nowinfo)
        if valid and nowinfo!=before:return yes('Header có Fill Accent 1 và hiệu ứng Shadow.', 'accent1 + shadow',nowinfo[:5])
        if nowinfo==before:return no('Header chưa thay đổi hiệu ứng chữ.','accent1 + shadow',nowinfo[:5])
        return unsure('Hiệu ứng Header được Word lưu dưới dạng khác; cần đối chiếu màu/theme trong Word.')
    if kind=='bullet_25b8':
        def definitions(zip_):
            n=w_nums(zip_)
            if n is None:return []
            out=[]
            for lvl in n.xpath('.//w:lvl',namespaces=N):
                vals=lvl.xpath('./w:lvlText/@w:val',namespaces=N)
                fonts=lvl.xpath('./w:rPr/w:rFonts',namespaces=N)
                f=[v.get(q('w','ascii'),'') or v.get(q('w','hAnsi'),'') for v in fonts]
                out.append((vals[0] if vals else '',f))
            return out
        cur=definitions(z);pre=definitions(b)
        match=lambda x:x[0]=='\u25B8' and any('Segoe UI Emoji'==font for font in x[1])
        if any(map(match,cur)) and not any(map(match,pre)):
            return yes('Đã khai báo bullet ▸ bằng Segoe UI Emoji.', 'U+25B8 Segoe UI Emoji',cur[-4:])
        if cur==pre:return no('Bullet hiện vẫn như đề gốc.', 'U+25B8 Segoe UI Emoji','Không đổi')
        return unsure('Danh sách có thay đổi nhưng chưa nhận diện chính xác phông và mã 25B8.')
    if kind.startswith('style_'):
        return _gold_compare(path,base,task,'Tên Style Set không được Office lưu thành trường có thể tin cậy trong DOCX.')
    if kind=='scroll_horizontal':
        shapes=now.xpath('.//*[local-name()="shape" or local-name()="sp"]')
        oldshapes=old.xpath('.//*[local-name()="shape" or local-name()="sp"]')
        found=[]
        for x in shapes:
            words=txt(x)
            if "Don't forget your calculator!" not in words:continue
            prsts=x.xpath('.//*[local-name()="prstGeom"]')
            geometries=[g.get('prst','') for g in prsts]
            oattrs=' '.join(str(k)+'='+str(v) for k,v in x.attrib.items())
            wrapping=x.xpath('.//*[local-name()="wrapSquare" or local-name()="wrap"]')
            found.append((geometries,oattrs,len(wrapping)))
        prior=any("Don't forget your calculator!" in txt(x) for x in oldshapes)
        if not found:return no('Chưa có hình Scroll với câu nhắc máy tính.','Horizontal Scroll + text','Không thấy')
        ok=not prior and any('horizontalScroll' in g or 'horizScroll' in g or 'Scroll' in a for gs,a,w in found for g in gs)
        if ok and any(w>0 for gs,a,w in found):
            return yes('Đã chèn Horizontal Scroll với câu đúng và Square wrapping.','scroll + wrapSquare + text',found)
        return unsure('Đã có nội dung nhắc nhưng chưa xác minh cả preset Scroll và Square wrap; kiểm tra tệp Word trực tiếp.')
    if kind=='picture_border_blue':
        def outlines(rt):
            ret=[]
            for pic in rt.xpath('.//*[local-name()="pic"]'):
                lines=pic.xpath('.//*[local-name()="spPr"]/*[local-name()="ln"]')
                for ln in lines:
                    color=ln.xpath('.//*[local-name()="schemeClr"]')
                    rgb=ln.xpath('.//*[local-name()="srgbClr"]')
                    for c in color:
                        ret.append(('theme',c.get('val'),[x.get('val') for x in c.xpath('./*[local-name()="lumMod"]')]))
                    for c in rgb:ret.append(('rgb',c.get('val'),[]))
            return ret
        cur=outlines(now);prior=outlines(old)
        if cur==prior:return no('Viền ảnh trang 1 chưa thay đổi so với đề.','Blue Accent1 Darker25%',cur)
        valid=any(kind=='theme' and value=='accent1' and '75000' in mods for kind,value,mods in cur)
        if valid:return yes('Viền ảnh đã dùng Accent 1, Darker 25%.','accent1 lumMod 75000',cur)
        return unsure('Viền ảnh đã thay đổi nhưng màu có thể lưu dưới RGB; chưa đủ căn cứ nhận Blue Accent 1 Darker 25%.')
    if kind=='capsule_3d_inline':
        names=[x.lower() for x in z.namelist()];before=[x.lower() for x in b.namelist()]
        models=[n for n in z.namelist() if n.lower().endswith(('.glb','.3mf','.fbx')) and n.lower() not in before]
        inlines=now.xpath('.//*[local-name()="inline"]')
        oldinline=old.xpath('.//*[local-name()="inline"]')
        teacher_asset=Path(base).parents[1]/'support'/'W365_B2'/'capsule.glb'
        exact=(teacher_asset.exists() and any(
            hashlib.sha256(z.read(name)).digest()==hashlib.sha256(teacher_asset.read_bytes()).digest()
            for name in models))
        if models and exact and len(inlines)>len(oldinline):
            return yes('Mô hình Capsule khớp tài nguyên và được đặt In Line with Text.','capsule.glb + inline',{'model':models,'inline':len(inlines)})
        if not models:return no('Chưa phát hiện mô hình 3D mới (Capsule).','capsule model','Không thấy 3D mới')
        return unsure('Mô hình 3D được nhúng nhưng chưa đối chiếu chính xác capsule.glb và In Line with Text.')
    if kind=='intense_emphasis_near_picture':
        ps=docpars(now);bs=docpars(old)
        def near(rt):
            pars=docpars(rt)
            pairs=[]
            for i,p in enumerate(pars[:-1]):
                if p.xpath('.//*[local-name()="pic" or local-name()="blip"]'):
                    for np in pars[i+1:i+4]:
                        if txt(np).strip():
                            pairs.append(np);break
            return pairs
        pairs=near(now);prior=near(old)
        for p in pairs:
            runs=[r for r in p.xpath('.//w:r',namespaces=N) if txt(r).strip()]
            if runs and all(any(x.casefold()=='intenseemphasis' for x in r.xpath('./w:rPr/w:rStyle/@w:val',namespaces=N)) for r in runs):
                if not any(txt(qp)==txt(p) and
                    all('IntenseEmphasis' in ''.join(r.xpath('./w:rPr/w:rStyle/@w:val',namespaces=N)) for r in qp.xpath('.//w:r') if txt(r))
                    for qp in prior):
                    return yes('Đoạn dưới ảnh sử dụng Intense Emphasis.','IntenseEmphasis',txt(p)[:110])
        return unsure('Chưa định vị chắc chắn đoạn văn dưới hình có kiểu Intense Emphasis; cần đối chiếu vị trí trong Word.')
    if kind=='copy_format_children':
        def pair(rt):
            ps=docpars(rt)
            idx=next((i for i,p in enumerate(ps) if 'Children Love Dinosaurs' in txt(p)),None)
            if idx is None or idx+2>=len(ps):return None
            return ps[idx+1],ps[idx+2]
        p=pair(now);bp=pair(old)
        if p is None or bp is None:return unsure('Không định vị được hai đoạn Children Love Dinosaurs.')
        if any(txt(p[i])!=txt(bp[i]) for i in range(2)):return unsure('Nội dung hai đoạn bị thay đổi; chỉ yêu cầu sao chép định dạng.')
        def fmt(s):
            ppr=s.find('./w:pPr',namespaces=N)
            props=[etree.QName(x).localname+'='+etree.tostring(x,method='c14n').decode() for x in ppr] if ppr is not None else []
            runs=[r for r in s.xpath('./w:r',namespaces=N) if txt(r)]
            runprops=[canon(r.find('./w:rPr',namespaces=N)) for r in runs]
            return (props,runprops)
        # Preserve paragraphs with possibly different run boundaries: paragraph-level
        # properties must match. Compare effective formatting where possible.
        fmt1,fmt2=fmt(p[0]),fmt(p[1]);old1,old2=fmt(bp[0]),fmt(bp[1])
        if fmt2==old2:return no('Đoạn thứ hai chưa nhận định dạng mới.','Định dạng giống đoạn một','Không đổi')
        if fmt1[0]==fmt2[0] and fmt1[1] and fmt2[1] and len(set(fmt1[1]))==1 and len(set(fmt2[1]))==1 and fmt1[1][0]==fmt2[1][0]:
            return yes('Đoạn thứ hai có định dạng đoạn và chữ khớp đoạn đầu.','Định dạng đoạn đầu', 'Khớp')
        return unsure('Có thay đổi định dạng nhưng chưa xác nhận đầy đủ tương đương với đoạn đầu.')
    if kind=='pencil_sketch':
        def effects(rt):
            return [etree.QName(el).localname for el in rt.xpath('.//*[contains(local-name(),"artistic") or contains(local-name(),"imgEffect")]')]
        cur=effects(now);prior=effects(old)
        val=[x for x in cur if 'pencilSketch' in x.casefold() or x.casefold()=='artisticpencilgrayscale']
        if val and cur!=prior:return yes('Có hiệu ứng Pencil Sketch cho hình.', 'Pencil Sketch', val)
        if cur==prior:return no('Ảnh chưa có thay đổi Artistic Effects.', 'Pencil Sketch',cur)
        return unsure('Ảnh đã có Artistic Effects, nhưng chưa xác định chính xác Pencil Sketch (ảnh minh họa có hover Paint Strokes).')
    if kind=='picture_bullet_taco':
        def p_bullets(zip_):
            nr=w_nums(zip_)
            if nr is None:return []
            return nr.xpath('./w:numPicBullet',namespaces=N)
        nowpb=p_bullets(z);oldpb=p_bullets(b)
        # Exact picture bullet depends on linked image in numbering rels.
        if len(nowpb)<=len(oldpb):
            return no('Chưa phát hiện hình Bullet mới trong Word numbering.', 'taco.png',len(nowpb))
        linkname='word/_rels/numbering.xml.rels'
        if linkname not in z.namelist():
            return unsure('Bullet ảnh mới có nhưng numbering rels bị thiếu.')
        relroot=xml(z,linkname)
        rels={el.get('Id'):el.get('Target') for el in relroot.xpath('//*[local-name()="Relationship"]')}
        teacher_asset=Path(base).parents[1]/'support'/'W365_B3'/'taco.png'
        if not teacher_asset.exists():return unsure('Không có ảnh taco.png gốc để xác minh.')
        expected_hash=hashlib.sha256(teacher_asset.read_bytes()).hexdigest()
        for bul in nowpb:
            ids=bul.xpath('.//*[local-name()="imagedata"]/@*[local-name()="id"]')
            for rid in ids:
                target=rels.get(rid,'')
                # word/_rels/numbering.xml.rels targets resolve under word/
                fn='word/'+target.lstrip('/')
                if fn not in z.namelist():continue
                sha=hashlib.sha256(z.read(fn)).hexdigest()
                if sha==expected_hash:
                    return yes('Picture Bullet là đúng ảnh taco.png gốc.', 'taco.png',fn)
        return unsure('Có Picture Bullet mới nhưng chưa đối chiếu chắc chắn với ảnh taco.png gốc; cần kiểm tra Word.')
    if kind=='delete_third_section2':
        def section_paras(rt):
            p=docpars(rt)
            # The actual Word Section 2 begins at a continuous section break.
            breaks=[i for i,x in enumerate(p) if x.xpath('./w:pPr/w:sectPr',namespaces=N)]
            if not breaks:return None
            # second section includes paragraphs after first break; title is first heading
            return p[breaks[0]+1:]
        oldp=section_paras(old);nowp=section_paras(now)
        if oldp is None or nowp is None:return unsure('Không nhận diện được ranh giới section 2.')
        def count_data(pp):return [txt(x) for x in pp if txt(x).strip()]
        before=count_data(oldp);after=count_data(nowp)
        if len(before)<4:return unsure('Section 2 không đủ đoạn để đối chiếu vị trí thứ ba.')
        third=before[3]  # title + 3 paragraphs
        expected=before[:3]+before[4:]
        if after==expected:return yes('Đã xóa chính xác đoạn thứ ba sau tiêu đề Section 2.',third,'Đã xóa, các đoạn khác giữ nguyên')
        if after==before:return no('Đoạn thứ ba của Section 2 vẫn còn.',third,'Chưa xóa')
        return unsure('Section 2 thay đổi nhiều nội dung khác; không đủ căn cứ chỉ chấm việc xóa một đoạn.')
    if kind=='move_picture_five_steps':
        def order(rt):
            body=rt.xpath('./w:body',namespaces=N)[0];entries=[]
            for p in body.xpath('./w:p',namespaces=N):
                entries.append((txt(p).strip(),len(p.xpath('.//*[local-name()="pic" or local-name()="blip"]'))))
            return entries
        nowo=order(now);before=order(old)
        label='Five Steps:'
        try:i=next(i for i,(t,d) in enumerate(nowo) if t==label);j=next(i for i,(t,d) in enumerate(before) if t==label)
        except StopIteration:return unsure('Không tìm thấy duy nhất tiêu đề Five Steps:')
        dest=any(draw>0 for t,draw in nowo[i+1:i+3])
        original=any(draw>0 for t,draw in before[j+1:j+3])
        if dest and not original:return yes('Ảnh đã được di chuyển xuống ngay sau tiêu đề Five Steps.','Ảnh dưới Five Steps',nowo[i:i+4])
        if not dest:return no('Ảnh chưa nằm ngay dưới Five Steps.', 'Ảnh dưới Five Steps',nowo[i:i+4])
        return unsure('Tệp đề đã có ảnh ở vị trí này; cần xác minh thao tác mới.')
    if kind=='picture_relaxed_perspective':
        def perspective(rt):
            return [x for x in rt.xpath('.//*[local-name()="prstGeom" or local-name()="camera"]') if
                    (x.get('prst','').casefold() in ('relaxedperspective','perspectiveleft','perspectiveright','perspectivefront'))]
        cur=perspective(now);prior=perspective(old)
        if cur and len(cur)>len(prior):
            return unsure('Ảnh có hiệu ứng 3D Perspective mới; chưa chứng minh đúng preset Relaxed Perspective, White.')
        return unsure('Tên Picture Style Relaxed Perspective, White không có mã định danh đủ ổn định; cần mẫu DOCX đã nghiệm thu.')
    if kind=='remove_personal_information':
        def props(zip_):
            r=xml(zip_,'docProps/core.xml') if 'docProps/core.xml' in zip_.namelist() else None
            names=('creator','lastModifiedBy','keywords','description','category')
            props={} if r is None else {etree.QName(x).localname:x.text for x in r if etree.QName(x).localname in names}
            settings=xml(zip_,'word/settings.xml') if 'word/settings.xml' in zip_.namelist() else None
            flag=bool(settings is not None and settings.xpath('.//*[local-name()="removePersonalInformation"]'))
            return props,flag
        now_props,flag=props(z);old_props,oldflag=props(b)
        before_personal=[(k,v) for k,v in old_props.items() if k in ('creator','lastModifiedBy') and v]
        removed=all(not now_props.get(k) for k,v in before_personal)
        if before_personal and removed:return yes('Đã xóa Author/Last Modified By trong Core Properties.','Thông tin cá nhân trống',now_props)
        if flag and not oldflag:return unsure('Word đã bật Remove Personal Information khi lưu; cần xác minh metadata người dùng còn lại.')
        if now_props==old_props:return no('Thông tin tác giả còn như đề gốc.','Thông tin cá nhân đã xóa',now_props)
        return unsure('Metadata khác đề gốc nhưng chưa xác định toàn bộ thông tin cá nhân đã xóa.')
    if kind=='vertical_box_smartart':
        prior=[n for n in b.namelist() if 'word/diagrams/data' in n]
        current=[n for n in z.namelist() if 'word/diagrams/data' in n]
        if len(current)<=len(prior):return no('Chưa chèn SmartArt mới.', 'Vertical Box List',len(current))
        layouts=[n for n in z.namelist() if n.startswith('word/diagrams/layout') and n not in b.namelist()]
        for n in layouts:
            rt=xml(z,n)
            unique=rt.get('uniqueId','')
            if 'vert' in unique.lower() and 'box' in unique.lower():
                return yes('Đã chèn SmartArt bố cục Vertical Box List.',unique,unique)
        return unsure('Có SmartArt mới nhưng chưa xác định chính xác layout Vertical Box List.')
    if kind=='smartart_intense_effect':
        qs=[n for n in z.namelist() if n.startswith('word/diagrams/quickStyle')]
        color=[n for n in z.namelist() if n.startswith('word/diagrams/colors')]
        if not qs or not color:return no('Không tìm thấy SmartArt Style/Colors.','Intense Effect + Colorful 2–3','none')
        identities=[]
        for n in qs+color:
            rt=xml(z,n);identities.append(rt.get('uniqueId',''))
        ok_style=any('intense' in x.lower() for x in identities)
        ok_colors=any(('accent2' in x.lower() and 'accent3' in x.lower()) or 'accent2_3' in x.lower() for x in identities)
        if ok_style and ok_colors:return yes('SmartArt có Intense Effect và Colorful Accent 2–3.','intense+accent2_3',identities)
        return unsure('SmartArt có thể sử dụng preset với GUID không chứa tên; cần mẫu giảng viên Word 365.')
    if kind=='facet_even_header':
        sections=now.xpath('.//w:sectPr',namespaces=N)
        flag=any(s.xpath('./w:titlePg',namespaces=N) for s in sections)
        oldflag=any(s.xpath('./w:titlePg',namespaces=N) for s in old.xpath('.//w:sectPr',namespaces=N))
        headers=[n for n in z.namelist() if re.fullmatch(r'word/header\d+\.xml',n)]
        if not flag:return no('Chưa bật Different First Page.','Facet Even Page, trừ trang đầu','flag absent')
        if not headers:return no('Chưa có Header sau trang đầu.','Facet Even Page','no header')
        return unsure('Đã có Header và Different First Page, nhưng chưa chứng minh mẫu Facet (Even Page) đúng.')
    if kind=='wordart_orange_shadow':
        target='The Ideal Moisture Content';ps=para(now,target);bs=para(old,target)
        if len(ps)!=1 or len(bs)!=1:return unsure('Không tìm đúng tiêu đề The Ideal Moisture Content.')
        p=ps[0]
        fills=p.xpath('.//*[local-name()="textFill"]//*[local-name()="schemeClr"]')
        outlines=p.xpath('.//*[local-name()="textOutline"]//*[local-name()="schemeClr"]')
        shadows=p.xpath('.//*[local-name()="outerShdw" or local-name()="innerShdw"]')
        color=[x.get('val') for x in outlines]
        white=bool(p.xpath('.//*[local-name()="textFill"]//*[local-name()="schemeClr" and (@val="bg1" or @val="lt1")] | .//*[local-name()="textFill"]//*[local-name()="srgbClr" and @val="FFFFFF"]'))
        if white and shadows and 'accent2' in color:
            return yes('WordArt có Fill White, Outline Orange Accent 2 và Shadow.', 'White + orange accent2 + shadow', {'fill':[x.get('val') for x in fills], 'outline':color})
        return unsure('Chưa xác nhận đủ Fill White, Outline Accent 2 và Hard Shadow ở đúng tiêu đề.')
    return unsure('Không hỗ trợ kiểm tra kiểu Word này.')

def _excel(path,base,kind):
  a=ExcelBook(path);b=ExcelBook(base)
  try:
    if kind=='chart_color_palette2':
        # The user's Summary chart uses chartEx and chart colorStyle. Excel 365
        # serializes Colorful Palette 2 as colorStyle id=11; original is id=13.
        target=[n for n in a.names if re.fullmatch(r'xl/charts/colors\d+\.xml',n)]
        prev=[n for n in b.names if re.fullmatch(r'xl/charts/colors\d+\.xml',n)]
        def values(book,names):
            return {n:xml(book.z,n).get('id','') for n in names}
        now=values(a,target);old=values(b,prev)
        if '11' in now.values() and '11' not in old.values():
            return yes('Biểu đồ Summary có Colorful Palette 2 (OOXML chartColorStyle id 11).','id=11',now)
        if now==old:return no('Bảng màu biểu đồ chưa thay đổi.', 'Colorful Palette 2, id 11',now)
        return unsure('Biểu đồ có thay đổi màu nhưng chưa nhận ra Colorful Palette 2 trong colorStyle.')
    if kind=='merge_downtown_data':
        sheet='Rent Revenue'
        old=b.sheet(sheet);new=a.sheet(sheet)
        if old is None or new is None:return unsure('Không tìm thấy trang tính Rent Revenue.')
        # Instructor capture proves the original blank column B gets removed/
        # consolidated for rows 2–7, while A's labels stay intact.
        from .grading_v14 import _xcell
        observations=[]
        expected=[]
        def val(book,c,r):return _xcell(book,sheet,f'{c}{r}')
        for r in range(2,8):
            original_a=val(b,'A',r);original_b=val(b,'B',r)
            expected_a=original_b if r==2 else original_a
            expected_b_to_g=[val(b,c,r) for c in 'CDEFGH']
            actual_a=val(a,'A',r)
            actual_b_to_g=[val(a,c,r) for c in 'BCDEFG']
            expected.append((expected_a,expected_b_to_g))
            observations.append((actual_a,actual_b_to_g))
        correct=observations==expected
        # Merge Across A:B would destroy Hillside Park and all values, not acceptable.
        if correct and observations!=[(val(b,'A',r),[val(b,c,r) for c in 'BCDEFG']) for r in range(2,8)]:
            return yes('Dữ liệu Downtown đã được hợp nhất thành một cột 6 hàng; các tên và giá trị còn lại giữ nguyên.', 'Rows 2–7 consolidated A:G',observations[:3])
        if observations==[(val(b,'A',r),[val(b,c,r) for c in 'BCDEFG']) for r in range(2,8)]:
            return no('Bảng Rent Revenue còn nguyên cấu trúc ban đầu; chưa gộp dữ liệu Downtown.', 'A2 Downtown + B2 Hillside Park',observations[:2])
        return unsure('Các ô A:G đã thay đổi nhưng không khớp kết quả trên ảnh; cần kiểm tra không mất dữ liệu.')
    return unsure('Không hỗ trợ kiểm tra kiểu Excel này.')
  finally:
    a.close();b.close()

def check(path,starter,task_id):
    kind=TARGETS.get(task_id)
    if kind is None:return None
    if task_id.startswith('W365_'):return _word(path,starter,kind,task_id)
    return _excel(path,starter,kind)
