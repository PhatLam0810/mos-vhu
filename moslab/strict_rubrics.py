"""Additional conservative, source-specific MOS 365 rubrics for V14.1.

Provenance: official new Vietnamese questions, actual new Office starters,
analysis logs from the instructor's task videos. The tests below operate on
saved Office XML. They are NOT an Office 365 certification.

A PASS requires a task-specific change, a unique target and intact required
content. Unknown valid Word/Excel serializations return REVIEW, not false FAIL.
"""
from collections import Counter
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
import re
from .grade import result, review
from .office_checks import ExcelBook, N, q, xml, norm

ADDONS = {
    'W365_B1_P1_T2':'thermometer_webdings',
    'W365_B1_P2_T2':'clear_formatted_paragraph',
    'W365_B1_P4_T2':'intense_emphasis_table_first_row',
    'W365_B1_P5_T3':'toc_level_one_only',
    'W365_B1_P6_T3':'start_111_prerequisites',
    'W365_B2_P3_T3':'citation_placeholder_fab1',
    'W365_B2_P5_T3':'sort_geological_period_and_dinosaur',
    'W365_B2_P5_T4':'velociraptor_level_three',
    'W365_B2_P6_T2':'bank_fees_to_two_column_table',
    'W365_B2_P7_T3':'corporate_events_five_bullets',
    'W365_B3_P6_T4':'unrivaled_snowfall_rewrite',
    'W365_B3_P6_T5':'start_2001_snowfall',
    'X365_B1_P2_T1':'copy_nv_title_format',
    'X365_B1_P3_T1':'fill_air_miles_formula',
    'X365_B1_P6_T3':'delete_tailspin_record',
    'X365_B1_P6_T5':'email_concat_contact',
    'X365_B1_P3_T3':'sort_country_city',
    'X365_B1_P3_T5':'new_clustered_column_miles_chart',
    'X365_B1_P3_T6':'chart_data_table_without_keys',
    'X365_B1_P5_T5':'summary_chart_alt',
    'X365_B2_P3_T5':'sales_chart_title_and_legend',
    'X365_B3_P2_T2':'copy_income_title_format',
    'X365_B3_P2_T5':'expense_filter_above_average',
    'X365_B3_P6_T3':'event_proper_last_first',
    'X365_B3_P7_T2':'custom_sort_menu_location_total',
}


def good(condition, explain, expected, observed):
    return result(bool(condition), explain, explain, str(expected), str(observed))

def unknown(message):
    return review(message, message)

def wtext(node):
    return ''.join(node.xpath('.//w:t/text()',namespaces=N))

def wparagraphs(root):
    return root.xpath('.//w:body/w:p',namespaces=N)

def rstyle(run):
    rpr=run.find('./w:rPr',namespaces=N)
    st=rpr.find('./w:rStyle',namespaces=N) if rpr is not None else None
    return st.get(q('w','val'),'') if st is not None else ''

def paragraphs_match(root,phrase):
    return [p for p in wparagraphs(root) if phrase.casefold() in wtext(p).casefold()]

def run_sym(run):
    # Word writes Insert > Symbol as <w:sym w:font='Webdings' w:char='F0E1'>.
    # Some Office versions emit a private-use Unicode w:t run with Webdings font.
    out=[]
    for sym in run.xpath('.//w:sym',namespaces=N):
        font=sym.get(q('w','font'),'');ch=sym.get(q('w','char'),'')
        try: idx=int(ch,16)&0xFF
        except ValueError: idx=None
        out.append((font.lower()=='webdings',idx==225,('w:sym',font,ch)))
    rp=run.find('./w:rPr',namespaces=N)
    fonts=rp.find('./w:rFonts',namespaces=N) if rp is not None else None
    font_tokens=[fonts.get(q('w',name),'') for name in ('ascii','hAnsi','cs')] if fonts is not None else []
    font_ok=any(x.casefold()=='webdings' for x in font_tokens)
    for t in run.xpath('./w:t/text()',namespaces=N):
        if len(t)==1 and (ord(t) & 0xFF)==225 and (ord(t)>=0xE000 or t=='\u00e1'):
            out.append((font_ok,True,('w:t',t,font_tokens)))
    return out

def word_check(path,starter,kind):
    with ZipFile(path) as z, ZipFile(starter) as baseline:
        root=xml(z,'word/document.xml'); old=xml(baseline,'word/document.xml')
        if kind=='thermometer_webdings':
            anchor='Caution: the baking tray remains hot after removal.'
            ps=paragraphs_match(root,anchor);bp=paragraphs_match(old,anchor)
            if len(ps)!=1 or len(bp)!=1:
                return unknown('Không tìm thấy duy nhất câu Caution trong đúng đoạn văn của bài gốc.')
            p,prev=ps[0],bp[0]
            before=wtext(prev);after=wtext(p)
            if before!=after:
                return unknown('Nội dung câu Caution đã bị chỉnh sửa; cần xem lại trước khi chấm ký hiệu.')
            # Read direct runs in order. Every symbol must precede the C of Caution,
            # not occur elsewhere in the document or after the sentence.
            runs=p.xpath('./w:r|./w:hyperlink/w:r',namespaces=N)
            seen_caution=False; matches=[]
            for run in runs:
                symbols=run_sym(run)
                if not seen_caution:
                    matches += symbols
                txt=wtext(run)
                if anchor in txt or ('Caution:' in txt):seen_caution=True
            if not seen_caution:return unknown('Câu Caution bị chia đoạn khác thường; cần kiểm tra trực tiếp trong Word.')
            old_syms=[sym for r in prev.xpath('./w:r|./w:hyperlink/w:r',namespaces=N) for sym in run_sym(r)]
            # Only a newly inserted, exact Webdings 225 qualifies.
            ok=any(f and code for f,code,meta in matches) and not any(f and code for f,code,meta in old_syms)
            return good(ok, 'Đã kiểm tra mã ký hiệu, phông Webdings và vị trí trước câu Caution.', 'Webdings code 225 before Caution',matches[:6])
        if kind=='citation_placeholder_fab1':
            # A source entry called Fab1 may already be present in customXml;
            # the task is to insert an actual citation field in the text.
            def citation_fields(rt):
                instr=' '.join(rt.xpath('.//w:instrText/text()',namespaces=N))
                simple=' '.join(n.get(q('w','instr'),'') for n in rt.xpath('.//w:fldSimple',namespaces=N))
                return instr+' '+simple
            now=citation_fields(root);before=citation_fields(old)
            actual=bool(re.search(r'\bCITATION\s+Fab1\b',now,re.I))
            prior=bool(re.search(r'\bCITATION\s+Fab1\b',before,re.I))
            return good(actual and not prior,'Đã chèn trường trích dẫn CITATION Fab1 vào tài liệu.', 'CITATION Fab1',actual)
        if kind in ('start_111_prerequisites','start_2001_snowfall'):
            target='Intermediate Algebra' if kind=='start_111_prerequisites' else 'Unrivaled Snowfall:'
            required=111 if kind=='start_111_prerequisites' else 2001
            ps=paragraphs_match(root,target);bp=paragraphs_match(old,target)
            if len(ps)!=1 or len(bp)!=1:return unknown('Không tìm đúng đoạn mở đầu danh sách '+target)
            def list_start(zx,rt,para):
                nums=para.xpath('./w:pPr/w:numPr/w:numId',namespaces=N)
                if len(nums)!=1:return None
                num_id=nums[0].get(q('w','val'))
                if 'word/numbering.xml' not in zx.namelist():return None
                numrt=xml(zx,'word/numbering.xml')
                num=numrt.xpath('./w:num[@w:numId=$ident]',namespaces=N,ident=num_id)
                if len(num)!=1:return None
                vals=num[0].xpath('./w:lvlOverride[@w:ilvl="0"]/w:startOverride/@w:val',namespaces=N)
                if vals:return int(vals[0])
                abstract=num[0].xpath('./w:abstractNumId/@w:val',namespaces=N)
                if not abstract:return None
                lv=numrt.xpath('./w:abstractNum[@w:abstractNumId=$ident]/w:lvl[@w:ilvl="0"]/w:start/@w:val',namespaces=N,ident=abstract[0])
                return int(lv[0]) if lv else 1
            new_start=list_start(z,root,ps[0]);old_start=list_start(baseline,old,bp[0])
            if new_start is None:return unknown('Cấp đánh số kế thừa từ style; cần kiểm tra trực tiếp Word.')
            return good(new_start==required and old_start!=required,
                f'Danh sách bắt đầu tại {required}, đúng đoạn đích.',required,{'actual':new_start,'original':old_start})
        if kind=='clear_formatted_paragraph':
            anchor='Payments may be';ps=paragraphs_match(root,anchor);bp=paragraphs_match(old,anchor)
            if len(ps)!=1 or len(bp)!=1:return unknown('Không định vị duy nhất đoạn Payments may be.')
            if wtext(ps[0])!=wtext(bp[0]):return unknown('Nội dung đoạn Payments đã đổi; không kết luận chỉ từ định dạng.')
            def fmt(p):
                ppr=p.find('./w:pPr',namespaces=N)
                nontrivial=[]
                if ppr is not None:nontrivial=[e for e in ppr if etree.QName(e).localname not in ('sectPr',)]
                formatted=[r.find('./w:rPr',namespaces=N) for r in p.xpath('./w:r',namespaces=N)]
                return len(nontrivial),sum(e is not None and len(e)>0 for e in formatted)
            now=fmt(ps[0]);prior=fmt(bp[0]);clean=(now[0]<=1 and now[1]==0 and (now!=prior))
            # Paragraph may inherit a format through style or retain a paragraph style;
            # when ambiguous, avoid a false FAIL for valid Word output.
            if not clean and now[0]<=1 and now[1]<=1:return unknown(f'Đoạn có thể kế thừa định dạng từ Styles; trạng thái trước/sau {prior}/{now}.')
            return good(clean,'Xóa định dạng trực tiếp của đoạn Payments, giữ nguyên nội dung.', 'no explicit run formatting', {'before':prior,'after':now})
        if kind=='intense_emphasis_table_first_row':
            t=root.xpath('.//w:tbl',namespaces=N);bt=old.xpath('.//w:tbl',namespaces=N)
            if len(t)!=1 or len(bt)!=1:return unknown('Không định vị duy nhất bảng của Project.')
            first=t[0].xpath('./w:tr[1]',namespaces=N)[0];bfirst=bt[0].xpath('./w:tr[1]',namespaces=N)[0]
            if wtext(first)!=wtext(bfirst):return unknown('Hàng đầu bảng đã thay đổi nội dung.')
            runs=[r for r in first.xpath('.//w:r',namespaces=N) if wtext(r)]
            before=[r for r in bfirst.xpath('.//w:r',namespaces=N) if wtext(r)]
            obs=[rstyle(r) for r in runs]
            status=bool(runs) and all(v.casefold()=='intenseemphasis' for v in obs) and not all(rstyle(r).casefold()=='intenseemphasis' for r in before)
            return good(status, 'Áp dụng Intense Emphasis cho toàn bộ chữ ở hàng đầu tiên của bảng.', 'IntenseEmphasis',obs)
        if kind=='toc_level_one_only':
            def fields(rt):
                return ' '.join(rt.xpath('.//w:instrText/text()',namespaces=N) + [n.get(q('w','instr'),'') for n in rt.xpath('.//w:fldSimple',namespaces=N)])
            now=fields(root);prior=fields(old)
            result_pat=r'\bTOC\b[^\n]*?\\o\s*["\u201c]?1-1["\u201d]?'
            ok=bool(re.search(result_pat,now,re.I)) and not bool(re.search(result_pat,prior,re.I))
            return good(ok, 'Trường mục lục TOC dùng duy nhất cấp 1 (\\o "1-1").','TOC \\o "1-1"',now[:300])
        if kind=='sort_geological_period_and_dinosaur':
            def rows(rt):
                tb=rt.xpath('.//w:tbl',namespaces=N)
                if len(tb)!=1:return None
                return [[norm(wtext(c)) for c in row.xpath('./w:tc',namespaces=N)] for row in tb[0].xpath('./w:tr',namespaces=N)]
            now=rows(root);before=rows(old)
            if not now or not before or len(now)!=len(before):return unknown('Bảng dữ liệu bị thiếu hoặc thay đổi số hàng.')
            head=[norm(x).casefold() for x in now[0]]
            if 'geological period' not in head or 'dinosaur' not in head:return unknown('Không xác định được hai cột cần sắp xếp.')
            ci=head.index('geological period');di=head.index('dinosaur')
            observed=[(norm(row[ci]).casefold(),norm(row[di]).casefold()) for row in now[1:]]
            valid=Counter(map(tuple,now[1:]))==Counter(map(tuple,before[1:])) and observed==sorted(observed) and now[1:]!=before[1:]
            return good(valid,'Giữ đủ bản ghi, Geological Period tăng dần rồi Dinosaur tăng dần.', '2-key ascending sort',observed[:6])
        if kind=='velociraptor_level_three':
            ps=paragraphs_match(root,'Velociraptor');bp=paragraphs_match(old,'Velociraptor')
            if len(ps)!=1 or len(bp)!=1:return unknown('Không định vị duy nhất mục Velociraptor.')
            p=ps[0]; lev=p.xpath('./w:pPr/w:numPr/w:ilvl',namespaces=N)
            # w:ilvl is zero-based; level 3 -> 2. Numbering via paragraph
            # style might require resolving inheritance, so REVIEW rather than FAIL.
            if not lev:return unknown('Cấp danh sách đang kế thừa từ paragraph style; cần Word để xác minh.')
            value=lev[0].get(q('w','val'))
            prev=bp[0].xpath('./w:pPr/w:numPr/w:ilvl',namespaces=N)
            return good(value=='2' and (not prev or prev[0].get(q('w','val'))!='2'),'Mục Velociraptor tại List Level 3.', 'w:ilvl=2',value)
        if kind=='bank_fees_to_two_column_table':
            def tab_rows(rt):
                allp=wparagraphs(rt)
                start=next((i for i,p in enumerate(allp) if 'Banking Fees' in wtext(p)),None)
                if start is None:return []
                vals=[]
                for p in allp[start+1:start+16]:
                    elems=p.xpath('.//w:r/w:t | .//w:r/w:tab',namespaces=N)
                    s=''.join(('\t' if etree.QName(el).localname=='tab' else (el.text or '')) for el in elems)
                    if '\t' in s:vals.append(tuple(s.split('\t',1)))
                return vals
            source_rows=tab_rows(old)
            # Source text often appears as tab-separated paragraphs; extract rows
            # strictly from those paragraphs, not loose 2-column tables elsewhere.
            if len(source_rows)<3:return unknown('Không trích đủ các dòng nguồn được ngăn bằng Tab ở Banking Fees.')
            candidate=[]
            for t in root.xpath('.//w:tbl',namespaces=N):
                rows=[[norm(wtext(c)) for c in row.xpath('./w:tc',namespaces=N)] for row in t.xpath('./w:tr',namespaces=N)]
                if rows and all(len(row)==2 for row in rows):candidate.append(rows)
            expected=[tuple(norm(x) for x in row) for row in source_rows]
            valid=any(all(r in [tuple(row) for row in rows] for r in expected) for rows in candidate)
            if len(candidate)>2 and not valid:return unknown('Nhiều bảng hai cột khác nhau; không thể khẳng định vị trí bảng mới.')
            return good(valid,'Bảng mới 2 cột bảo toàn tất cả các dòng tab-delimited của Banking Fees.',len(expected),len(candidate))
        if kind=='corporate_events_five_bullets':
            allp=wparagraphs(root); bp=wparagraphs(old)
            def active(ps):
                i=next((i for i,p in enumerate(ps) if wtext(p).strip().casefold().startswith('corporate events')),None)
                return ps[i:i+5] if i is not None else None
            cand=active(allp);prev=active(bp)
            if not cand or len(cand)!=5 or not prev:return unknown('Không tìm đủ 5 đoạn bắt đầu từ Corporate Events.')
            if [wtext(p) for p in cand]!=[wtext(p) for p in prev]:return unknown('Nội dung 5 mục đã thay đổi, cần giảng viên kiểm tra.')
            def bullet(p):
                pr=p.find('./w:pPr',namespaces=N)
                if pr is None:return False
                num=pr.find('./w:numPr',namespaces=N)
                st=pr.find('./w:pStyle',namespaces=N)
                return num is not None or (st is not None and 'listbullet' in st.get(q('w','val'),'').casefold())
            return good(all(map(bullet,cand)) and not all(map(bullet,prev)),'5 đoạn Corporate Events đã chuyển thành danh sách bullet.','five list paragraphs',[bullet(p) for p in cand])
        if kind=='unrivaled_snowfall_rewrite':
            anchor='Unrivaled Snowfall:'
            ps=paragraphs_match(root,anchor);bp=paragraphs_match(old,anchor)
            if len(ps)!=1 or len(bp)!=1:return unknown('Không định vị duy nhất mục Unrivaled Snowfall.')
            now=wtext(ps[0]);before=wtext(bp[0])
            req='earning Utah its reputation for having "The Greatest Snow on Earth."'
            ok=req in now and before!=now and now.startswith(anchor)
            return good(ok,'Thay nội dung của đúng mục Unrivaled Snowfall theo câu hỏi tiếng Việt.',req,now[-180:])
    return unknown('Chưa hỗ trợ kiểu kiểm tra Word này.')


def x_style_id(book,sheet,ref):
    c=book.cell(sheet,ref)
    return int(c.get('s','0')) if c is not None else 0

def table_header_and_rows(book,sheet):
    tb=book.tables(sheet)
    if len(tb)!=1:return None
    ref=tb[0].get('ref','')
    start,end=ref.split(':');match=re.match(r'([A-Z]+)(\d+)',start);m2=re.match(r'([A-Z]+)(\d+)',end)
    if not (match and m2):return None
    def colnum(s):
        v=0
        for c in s:v=v*26+ord(c)-64
        return v
    def letter(n):
        out=''
        while n:n,r=divmod(n-1,26);out=chr(r+65)+out
        return out
    cmin,cmax=colnum(match[1]),colnum(m2[1]);begin,end=int(match[2]),int(m2[2])
    values=[]
    for row in range(begin,end+1):
        values.append([norm(book.text(book.cell(sheet,f'{letter(col)}{row}'))) for col in range(cmin,cmax+1)])
    return values

def xls_check(path,starter,kind):
    a=ExcelBook(path);b=ExcelBook(starter)
    try:
        if kind=='fill_air_miles_formula':
            # The starter contains a sample formula at E6. Completing only E6
            # MUST NOT PASS. Check every row through the end of the table.
            tb=b.tables('Air Miles')
            if len(tb)!=1:return unknown('Không định vị duy nhất bảng Air Miles.')
            ref=tb[0].get('ref','')
            last=int(re.search(r'\d+$',ref).group())
            if last<=7:return unknown('Không có đủ dòng dữ liệu cần sao chép công thức.')
            invalid=[]
            for row in range(6,last+1):
                addr=f'E{row}'
                fn=(a.formula('Air Miles',addr) or '').replace(' ','').upper()
                old=(b.formula('Air Miles',addr) or '').replace(' ','').upper()
                correct=bool(fn) and ('[AIR MILES]' in fn or f'D{row}' in fn)
                if row>6 and not fn:correct=False
                if not correct:invalid.append(addr)
            return good(not invalid and a.formula('Air Miles','E7')!=b.formula('Air Miles','E7'),
                'Sao chép công thức Bonus Air Miles từ E6 đến cuối bảng.', f'E6:E{last} with formula',invalid or 'all formula cells present')
        if kind=='delete_tailspin_record':
            before=table_header_and_rows(b,'New Acc');after=table_header_and_rows(a,'New Acc')
            if not before or not after:return unknown('Không định vị bảng New Acc của bài gốc.')
            header=[x.lower() for x in before[0]]
            if 'account' not in header:return unknown('Không tìm thấy cột Account trong bảng New Acc.')
            col=header.index('account')
            erased=[row for row in before[1:] if row[col].casefold()=='tailspin toys']
            if len(erased)!=1:return unknown('Bản gốc không có đúng một dòng Tailspin Toys.')
            expected=[row for row in before[1:] if row[col].casefold()!='tailspin toys']
            valid=Counter(map(tuple,expected))==Counter(map(tuple,after[1:])) and len(after[1:])==len(expected)
            return good(valid,'Xóa đúng bản ghi Tailspin Toys khỏi bảng New Acc; bảo toàn các dòng khác.',len(expected),{'rows':len(after)-1,'tailspin_present':any(row[col].casefold()=='tailspin toys' for row in after[1:])})
        if kind=='email_concat_contact':
            before=table_header_and_rows(b,'Contact');after=table_header_and_rows(a,'Contact')
            if not before or not after:return unknown('Không định vị bảng Contact.')
            if len(after)!=len(before):return unknown('Số bản ghi bảng Contact đã thay đổi.')
            # Actual starter header has a typo: Emmail Address. It is column C.
            if 'emmail address' not in before[0][2].casefold():return unknown('Bảng nguồn không phải bảng Contact đã xác định.')
            tb=b.tables('Contact')[0];start,end=tb.get('ref').split(':');first=int(re.search(r'\d+$',start).group())+1;last=int(re.search(r'\d+$',end).group())
            problems=[]
            for row in range(first,last+1):
                fn=(a.formula('Contact',f'C{row}') or '').upper().replace(' ','').replace('_XLFN.','')
                valid='CONCAT(' in fn and '@GMAIL.COM' in fn and ('FIRSTNAME' in fn and 'LASTNAME' in fn or f'A{row}' in fn and f'B{row}' in fn)
                if not valid:problems.append(row)
            return good(not problems,'Công thức ghép tên/họ thành email trong cột C và thêm @gmail.com.',f'C{first}:C{last}',problems[:8])
        if kind=='sales_chart_title_and_legend':
            from .grading_v14 import _find_chart_for_sheet
            ch=_find_chart_for_sheet(a,'Sales Data');before=_find_chart_for_sheet(b,'Sales Data')
            if not ch:return unknown('Không tìm thấy chart trên Sales Data.')
            obs=[]
            for _,rt in ch:
                title=' '.join(rt.xpath('.//*[local-name()="title"]//*[local-name()="t"]/text()'))
                legend=rt.xpath('.//*[local-name()="legend"]/*[local-name()="legendPos"]')
                pos=[x.get('val') for x in legend]
                obs.append((title,pos))
            # The task identifies the bar chart, not other charts on this sheet.
            valid=any('sale total' in title.casefold() and 'b' in pos for title,pos in obs)
            old=any('sale total' in ' '.join(rt.xpath('.//*[local-name()="title"]//*[local-name()="t"]/text()')).casefold() for _,rt in before)
            return good(valid and not old, 'Biểu đồ cột Sales Data có Title Sale Total và Legend ở dưới.', 'Sale Total / legend bottom', obs)
        if kind=='expense_filter_above_average':
            tables=a.tables('Income')
            target=[]
            for tbl in tables:
                cols=[e.get('name','') for e in tbl.xpath('./x:tableColumns/x:tableColumn',namespaces=N)]
                if 'Expense' not in cols:continue
                col=cols.index('Expense')
                filters=tbl.xpath('.//x:filterColumn[@colId=$idx]//x:dynamicFilter',namespaces=N,idx=str(col))
                target.extend(e.get('type') for e in filters)
            return good('aboveAverage' in target,'AutoFilter cột Expense trên bảng Income chọn Above Average.','aboveAverage',target)
        if kind=='event_proper_last_first':
            # The first existing example at C4 uses the wrong name order.
            # The actual target is FIRST Excel Table, FullName column C.
            tables=a.tables('Event');oldtables=b.tables('Event')
            if not tables or not oldtables:return unknown('Không tìm thấy bảng Event.')
            tbl=next((t for t in tables if [e.get('name','') for e in t.xpath('./x:tableColumns/x:tableColumn',namespaces=N)][:3]==['Firstname','Lastname','FullName']),None)
            if tbl is None:return unknown('Không định vị chính xác cột FullName trong bảng Event.')
            start,end=tbl.get('ref').split(':');first=int(re.search(r'\d+$',start).group())+1;last=int(re.search(r'\d+$',end).group())
            errors=[];changed=0
            for i in range(first,last+1):
                addr=f'C{i}';formula=(a.formula('Event',addr) or '').upper().replace('_XLFN.','').replace(' ','')
                original=(b.formula('Event',addr) or '').upper().replace('_XLFN.','').replace(' ','')
                iscorrect=('PROPER(' in formula and ('CONCAT(' in formula or 'TEXTJOIN(' in formula)
                      and 'LASTNAME' in formula and 'FIRSTNAME' in formula
                      and formula.index('LASTNAME')<formula.index('FIRSTNAME'))
                if not iscorrect:errors.append(addr)
                if formula!=original:changed+=1
            return good(not errors and changed>0,'Cột FullName dùng PROPER(CONCAT(Lastname," ",Firstname)) trên toàn bộ dòng.',f'C{first}:C{last}',{'invalid':errors[:6],'changed':changed})
        if kind=='copy_nv_title_format':
            original=[x_style_id(b,'Programs','A1'),x_style_id(b,'Programs','A2')]
            target=[x_style_id(a,'Programs','A1'),x_style_id(a,'Programs','A2')]
            desired=[x_style_id(a,'NV','A1'),x_style_id(a,'NV','A2')]
            if [a.text(a.cell('Programs',r)) for r in ('A1','A2')]!=[b.text(b.cell('Programs',r)) for r in ('A1','A2')]:
                return unknown('Tiêu đề hoặc tiêu đề phụ trên Programs đã đổi nội dung.')
            return good(target==desired and target!=original,'Định dạng Programs!A1:A2 khớp NV!A1:A2; giữ nguyên chữ.',desired,target)
        if kind=='copy_income_title_format':
            source=[x_style_id(a,'Income',f'{col}2') for col in 'ABCDEFG']
            target=[x_style_id(a,'Cost',f'{col}2') for col in 'ABCDEFG']
            before=[x_style_id(b,'Cost',f'{col}2') for col in 'ABCDEFG']
            cm=a.sheet('Cost')
            has_merged=bool(cm and cm[0].xpath('.//x:mergeCell[@ref="A2:G2"]',namespaces=N))
            if a.text(a.cell('Cost','A2'))!=b.text(b.cell('Cost','A2')):
                return unknown('Nội dung Cost!A2 đã bị sửa; yêu cầu chỉ sao chép định dạng.')
            # A2:G2 is a merged source. Some Office versions transfer merged
            # cells when format painting: check A2 format and merged state.
            ok=source[0]==target[0] and target[0]!=before[0] and has_merged
            return good(ok,'Cost!A2:G2 có cùng định dạng tiêu đề và vùng gộp như Income!A2:G2.',{'source_style':source[0],'merged':True},{'target_style':target[0],'merged':has_merged})
        if kind in ('sort_country_city','custom_sort_menu_location_total'):
            sh='NY City' if kind=='sort_country_city' else 'Income'
            rows=table_header_and_rows(a,sh);old=table_header_and_rows(b,sh)
            if not rows or not old or rows[0]!=old[0] or len(rows)!=len(old):
                return unknown('Không định vị được cùng một Excel Table hoặc header đã đổi.')
            if Counter(map(tuple,rows[1:]))!=Counter(map(tuple,old[1:])):
                return unknown('Các bản ghi trong bảng đã bị thêm, xóa hoặc thay giá trị; không chấm riêng Task sắp xếp.')
            hdr=[x.casefold().strip() for x in rows[0]]
            if kind=='sort_country_city':
                if not all(n in hdr for n in ('country','city')):return unknown('Không định vị được cột Country và City.')
                c,d=hdr.index('country'),hdr.index('city')
                key=lambda rr:(rr[c].casefold(),rr[d].casefold())
                desc='Country A–Z; City A–Z'
            else:
                for n in ('menu item','location','total'):
                    if n not in hdr:return unknown('Thiếu cột '+n)
                ci,li,ti=hdr.index('menu item'),hdr.index('location'),hdr.index('total')
                def menu_order(name):
                    # The exact custom list begins with Taco Meal then Riblet Meal;
                    # unspecified menu names follow in Excel's natural text order.
                    n=name.casefold()
                    if n=='taco meal':return (0,'')
                    if n=='riblet meal':return (1,'')
                    return (2,n)
                def numeric(s):
                    try:return float(s.replace(',','').replace('$',''))
                    except ValueError:return None
                # GRAND TOTAL is a summary row in the original Excel Table; never
                # sort this row together with ordinary records.
                def is_total(rr):return rr[li].casefold()=='grand total' and not rr[ci]
                if any(numeric(rr[ti]) is None for rr in rows[1:] if not is_total(rr)):
                    return unknown('Giá trị Total không thể đọc/so sánh số từ tệp đã lưu.')
                key=lambda rr:((9,'') if is_total(rr) else menu_order(rr[ci]),rr[li].casefold(),-numeric(rr[ti]) if numeric(rr[ti]) is not None else 0)
                desc='Taco Meal first, Riblet Meal second; Location A-Z; Total descending'
            keys=[key(rr) for rr in rows[1:]]
            ok=(keys==sorted(keys) and rows[1:]!=old[1:])
            return good(ok,desc, 'correct sort order + original records intact',keys[:6])
        if kind=='chart_data_table_without_keys':
            # chart must belong to Air Miles worksheet; never any chart anywhere.
            from .grading_v14 import _find_chart_for_sheet
            now=_find_chart_for_sheet(a,'Air Miles');prior=_find_chart_for_sheet(b,'Air Miles')
            if len(now)!=1:return unknown('Không định vị duy nhất biểu đồ Air Miles để kiểm tra Data Table.')
            chart=now[0][1];tb=chart.xpath('.//*[local-name()="dTable"]')
            old_tb=bool(prior and prior[0][1].xpath('.//*[local-name()="dTable"]'))
            if not tb:return good(False,'Biểu đồ Air Miles chưa có Chart Data Table.','Data Table without legend keys','missing')
            key=[n.get('val','1') for n in tb[0].xpath('.//*[local-name()="showLegendKeys"]')]
            # OOXML default legend keys=false? Explicit false is unambiguous,
            # missing attribute may be a valid default but requires Office.
            if not key:return unknown('Data Table tồn tại nhưng không thể xác định cờ Legend Keys.')
            return good(not old_tb and all(v in ('0','false') for v in key),'Biểu đồ Air Miles có Data Table nhưng không có Legend Keys.', 'showLegendKeys=0',key)
        if kind=='summary_chart_alt':
            def chart_descriptions(book):
                sheet=book.sheet('Summary');
                if sheet is None:return []
                sh,path,_=sheet
                rpath=path.rsplit('/',1)[0]+'/_rels/'+path.rsplit('/',1)[-1]+'.rels'
                rel=book._rels(rpath)
                targets=[]
                for e in sh.xpath('.//*[local-name()="drawing"]'):
                    rid=e.get(q('r','id'))
                    if rid in rel:targets.append(book.part(path,rel[rid]))
                obs=[]
                for target in targets:
                    if target not in book.names:continue
                    d=xml(book.z,target)
                    for frame in d.xpath('.//*[local-name()="graphicFrame"]'):
                        for attr in frame.xpath('.//*[local-name()="cNvPr"]'):
                            obs.append(attr.get('descr',''))
                return obs
            prior=chart_descriptions(b);now=chart_descriptions(a)
            ok='Renewal Data' in now and 'Renewal Data' not in prior
            return good(ok,'Alt Text Description của biểu đồ Summary phải là Renewal Data.','Renewal Data',now)
        if kind=='new_clustered_column_miles_chart':
            from .grading_v14 import _find_chart_for_sheet
            now=_find_chart_for_sheet(a,'NY City');prior=_find_chart_for_sheet(b,'NY City')
            if len(now)<1:return good(False,'Chưa có biểu đồ cột ghép trên worksheet NY City.','Clustered Column','none')
            found=[]
            for _,ch in now:
                bars=ch.xpath('.//*[local-name()="barChart"]')
                for bar in bars:
                    direction=[e.get('val') for e in bar.xpath('./*[local-name()="barDir"]')]
                    grouping=[e.get('val') for e in bar.xpath('./*[local-name()="grouping"]')]
                    forms=' '.join(bar.xpath('.//*[local-name()="f"]/text()')).upper()
                    found.append((direction,grouping,forms))
            prior_count=len(prior)
            ok=any('col' in d and 'clustered' in g and 'B' in f and 'D' in f for d,g,f in found) and len(now)>prior_count
            if any('col' in d and 'clustered' in g for d,g,_ in found) and not ok:
                return unknown('Có biểu đồ cột ghép nhưng chưa xác minh đúng hai vùng City/Air Miles hoặc chưa có biểu đồ mới.')
            return good(ok,'Biểu đồ Clustered Column mới với City trên trục hoành và Air Miles là giá trị.', 'column clustered B/D',found[:2])
    finally:
        a.close();b.close()
    return unknown('Chưa hỗ trợ kiểu kiểm tra Excel này.')


def check_addon(path,starter,task_id):
    kind=ADDONS.get(task_id)
    if kind is None:return None
    return word_check(path,starter,kind) if task_id.startswith('W365_') else xls_check(path,starter,kind)
