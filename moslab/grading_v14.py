"""MOS VHU 365: replacement rubrics for the user's NEW six Practice ZIPs.

Each automated PASS requires a semantically identified change in the Office file.
Pending tasks are REVIEW (never synthetic PASS). Every rule is provisional until
positive AND negative fixtures are validated on Microsoft Office 365 Windows.

No V13/V12/2019 grading IDs, results, or answer keys are consulted here.
"""
from pathlib import Path
from zipfile import ZipFile
from collections import Counter
from lxml import etree
import re, math, posixpath, hashlib, unicodedata
from .grade import result, review
from .office_checks import evaluate, ExcelBook, N, q, xml, norm

R = {}
def rules(prefix, group):
    for suffix, spec in group.items():
        R[prefix + '_P'+str(suffix[0])+'_T'+str(suffix[1])] = spec

# Rule names/targets independently transcribed from the new Vietnamese questions.
rules('W365_B1',{
 (1,1):('word_first_page_header',),
 (1,3):('word_line_multiple',1.4),
 (1,6):('word_image_wrap','tight'),
 (2,1):('word_margins',1.2,1.2,0.7,0.7),
 (2,3):('word_table_cell_spacing',0.05),
 (2,4):('word_endnotes_all',),
 (3,3):('word_footnote','Free membership'),
 (3,4):('word_tracked_changes_clean',),
 (4,3):('word_section_type','continuous'),
 (4,4):('word_repeat_header',),
 (4,5):('word_inserted_image','map.jpg'),
 (5,1):('word_replace','repair','maintain','body'),
 (5,2):('word_table_merged_row','Programs at other universities',1),
 (5,4):('word_image_wrap','square'),
 (5,5):('word_resolved_comment',),
 (6,1):('word_bookmark','Students'),
 (6,2):('word_table_new',6,2,'Grade','Grade Range'),
})
rules('W365_B2',{
 (1,1):('sidecar_file','Memo.txt'),
 (2,1):('sidecar_file','MeetingPlan.dotx'),
 (3,1):('word_landscape_section',),
 (3,2):('word_table_width',2.2),
 (3,3):('word_bibliography_source','Fab1'),
 (3,5):('word_image_alt','Process flow'),
 (4,1):('word_page_border',3),
 (4,2):('word_remove_headers_watermarks',),
 (4,3):('word_exact_last_paras',14),
 (4,5):('word_columns',2,0.32),
 (5,1):('core_property','category','Dinosaurs'),
 (5,5):('word_inserted_image','Triceratops.glb'),
 (6,1):('word_replace','available balance','balance','body'),
 (6,3):('word_toc_added',),
 (6,4):('word_add_text','24-hour account access'),
 (6,5):('word_deleted_comment','3,000'),
 (7,2):('word_table_merged_row','Contact Us',1),
 (7,4):('word_footnote','Digital files included.'),
 (7,5):('word_tracked_changes_clean',),
})
rules('W365_B3',{
 (1,2):('word_highlight_phrase','tangy BBQ drizzle','green'),
 (1,4):('word_symbol_after','Mexican','®'),
 (1,6):('word_landscape_section',),
 (1,7):('core_property','title','Taco cart'),
 (2,1):('word_table_merged_row','last',-1),
 (2,2):('word_table_alt','Remote Control','Rock Crawling RC'),
 (2,3):('word_shape','star8'),
 (2,4):('word_shape_text','Star'),
 (3,1):('word_watermark','DO NOT COPY'),
 (3,2):('word_source_year',2026),
 (3,5):('word_section_type','evenPage'),
 (4,1):('word_table_new',4,5,None,None),
 (4,2):('word_table_style','GridTable4Accent3'),
 (4,3):('word_header_text','Master Desktop Support'),
 (4,4):('word_bookmark','Time'),
 (5,1):('word_insert_text_from_doc','com.docx'),
 (5,3):('word_has_text','Texture Secret'),
 (5,5):('word_cover_text',('Gourmet Fudge','TOCKIST')),
 (6,1):('word_replace','falls','drops','body'),
 (6,2):('word_add_text','Short Term Forecast'),
 (6,3):('word_inserted_image','mountain.jpg'),
 (6,7):('word_bookmark_deleted_content','Forecast'),
})

rules('X365_B1',{
 (1,1):('excel_import','Subs.txt','Subs','A1',False),
 (1,2):('excel_col_width','Class hours',2,7,12),
 (1,3):('excel_sparkline_rows','Inscription','column',6,14,'F','C','E'),
 (1,4):('excel_table_to_range','Class'),
 (1,5):('excel_chart_sheet','Grads Chart'),
 (1,6):('excel_chart_axis_title','Hours'),
 (2,2):('excel_table_name','NV','NV'),
 (2,3):('excel_row_stripes','NV'),
 (2,4):('excel_formula_cell','Criteria','B28','SUM',('Total1','Total2','Total3')),
 (2,5):('excel_formula_cell','Exams','E14','COUNTBLANK',()),
 (2,6):('excel_chart_legend','Result',False),
 (3,1):('excel_fill_formula','Air Miles','E6',None),
 (3,2):('excel_clear_cf','Air Miles'),
 (3,4):('excel_formula_cell','NY City','D15','MAX',()),
 (4,1):('excel_freeze','Products',2),
 (4,2):('excel_alignment','Products','A1','left'),
 (4,3):('excel_iconset','Products','Quantity','3TrafficLights2'),
 (4,4):('excel_table_style','Products','TableStyleMedium1'),
 (4,5):('excel_formula_header','Products','Estimated Value','*',('INCREASE',)),
 (5,1):('excel_print_area','Jan','$A$4:$D$25'),
 (5,3):('excel_filter_value','Mar','Policy Type','PM'),
 (5,4):('excel_formula_header','Feb','Discount','IF',()),
 (6,1):('excel_clear_named','Ex_Rate'),
 (6,2):('excel_num_format','Exchange','B5:D9',2),
 (6,3):('excel_delete_table_record','New Acc','Tailspin Toys'),
 (6,4):('excel_formula_header','Large Acc','Monthly Average','AVERAGE',()),
 (6,5):('excel_formula_header','Contact','Email Address','CONCAT',('@GMAIL.COM',)),
 (6,6):('excel_chart_switch_series','New Acc'),
})
rules('X365_B2',{
 (1,1):('excel_table_name','Inven','Product'),
 (1,2):('excel_chart_title_labels','Inven','right'),
 (1,3):('excel_wrap','Points','A5:G5'),
 (1,4):('excel_grade_average','Points','F6:F29'),
 (1,5):('excel_cell_style','Inven','A2','Title'),
 (2,1):('excel_wrap','Overview','A4:F4'),
 (2,2):('excel_chart_style','Overview',7),
 (2,3):('excel_cf_greater','Revenue','B5:B12',660000),
 (2,4):('excel_formula_header','Revenue','Qr 2','*',('Q2_INCREASE',)),
 (2,5):('excel_named_range','Program','Overview','$A$5:$A$17'),
 (3,1):('excel_formula_header','Overview','Agent ID','LEFT',()),
 (3,2):('excel_header_alignment','New Rules','Agent','left',2),
 (3,3):('excel_table_style','Overview','TableStyleMedium3',True),
 (3,4):('core_property','title','Product'),
 (3,5):('excel_chart_title','Sales Data','Sale Total'),
 (4,1):('excel_filter_value','Vacation','Country','Italy'),
 (4,2):('excel_chart_type','Rates','pie'),
 (4,3):('excel_formula_header','Vacation','ID','LEFT',()),
 (4,4):('excel_col_width','Goods',3,6,13),
 (4,5):('excel_new_table','Rates','A2:B15','TableStyleLight14'),
 (5,1):('excel_clear_named','LanHead2'),
 (5,2):('excel_row_height','Down',[27],70),
 (5,3):('excel_cell_style','Down','A27','20% - Accent 2'),
 (5,4):('excel_new_table','Down','A3:B23','TableStyleLight19'),
 (5,5):('excel_date_footer_normal','Down'),
 (6,2):('excel_row_height','Rent Revenue',[1,2],32),
 (6,3):('excel_rename_sheet_color','Overview','Local Market Sales','blue'),
 (6,4):('excel_hyperlink','Local Market','A1','URL','https://lms.fsel.edu.vn/'),
 (6,5):('excel_fit_one_page','Local Market'),
})
rules('X365_B3',{
 (1,1):('excel_import','TechGadgets.txt',None,None,True),
 (1,2):('excel_remove_hyperlink','Auto Parts Inventory','C25'),
 (1,3):('excel_clear_cf','Auto Parts Inventory','Inventory'),
 (1,4):('excel_new_table','Electronics Inventory','A3:F13','TableStyleMedium6'),
 (1,5):('excel_chart_style','Auto Parts Inventory',9),
 (2,1):('excel_page_view_break','Cost',21),
 (2,3):('excel_formula_cell','Income','A28','AVERAGE',()),
 (2,4):('excel_chart_add_series','Income','Total Revenue'),
 (2,5):('excel_filter_above_avg','Income','Expense'),
 (3,1):('excel_fill_sparklines','Shipping','Trend'),
 (3,2):('excel_table_total_row','Working Hours'),
 (3,3):('excel_if_exact','Working Hours','H4','J4',40,'Yes','No'),
 (3,4):('excel_upper_exact','Working Hours','I4','A4'),
 (3,5):('excel_chart_type','Working Hours','bar_col'),
 (4,1):('excel_insert_col_A','Units Sold'),
 (4,2):('excel_split_exact','Units Sold','A7'),
 (4,3):('excel_freeze','Hardware',3),
 (4,4):('excel_row_stripes','Units Sold'),
 (4,5):('excel_formula_span','Hardware','B4:B18','LEFT',()),
 (5,1):('excel_table_style','Qtr3','TableStyleLight17'),
 (5,2):('excel_num_format_header','Qtr3','Total',0),
 (5,3):('excel_formula_header','Qtr 4','Result','IF',('PASS','100000')),
 (5,4):('excel_sparkline_single','Qtr 4','E16','E10:E14','column'),
 (6,1):('excel_hide_rows','Event',[2,3,4]),
 (6,2):('excel_delete_col_J','Event'),
 (6,3):('excel_formula_header','Event','FullName','PROPER',('LASTNAME','FIRSTNAME')),
 (6,4):('excel_print_titles','Event','$1:$3'),
 (7,1):('excel_row_stripes','Food Stock'),
 (7,3):('excel_formula_fullrange','Food Stock','G1','AVERAGE','Cost'),
 (7,4):('excel_formula_fullrange','Food Stock','G2','MIN','Cost'),
 (7,5):('excel_remove_duplicates','Food Stock','Food Item'),
})

# OfficeChecks rules: the utility is reused, but *all* mapping/answers above are new V14 rules.
CORE_TYPES={
'core_property','word_replace','word_table_cell_spacing','word_footnote','word_bookmark','word_table_new',
'word_repeat_header','word_section_type','word_symbol_after','word_add_text','word_margins','word_header_text','word_table_alt',
'excel_col_width','excel_table_name','excel_row_stripes','excel_clear_cf','excel_freeze','excel_alignment',
'excel_wrap','excel_print_area','excel_print_titles','excel_named_range','excel_hide_rows',
'excel_row_height','excel_remove_hyperlink','excel_clear_named','excel_table_to_range',
'excel_chart_sheet','excel_table_style','excel_new_table','excel_filter_value',
'excel_header_alignment','excel_date_footer_normal','excel_fit_one_page','excel_table_total_row','excel_page_view_break',
}

def pf(ok,detail,expected='',observed=''):
    return result(ok,detail,detail,str(expected),str(observed))
def maybe(detail):return review(detail,detail)
def text_root(z,name):return xml(z,name)
def _docparts(z,prefix):return [s for s in z.namelist() if re.fullmatch(prefix,s)]
def _texts(p):return ''.join(p.xpath('.//w:t/text()',namespaces=N))
def _docroot(z):return text_root(z,'word/document.xml')
def _wprop(e,name):return e.get(q('w',name)) if e is not None else None

def word_extra(path,starter,rule):
    typ,*args=rule
    if typ=='sidecar_file':
        expected=args[0]
        base=Path(path).parent
        paths=[base/'HoTro'/'Documents'/expected,base/'HoTro'/expected,base/expected]
        # The designated work directory is the only location the application can safely grade.
        hits=[p for p in paths if p.exists()]
        if not hits:return maybe(f'Tệp đầu ra {expected} có thể được lưu ở Documents hoặc vị trí mặc định của Word; phần mềm chưa xác minh được vị trí và nguồn gốc. Không tự chấm sai.')
        return pf(any(p.stat().st_size>0 for p in hits),f'Đã tìm thấy {expected} trong thư mục nộp bài.',expected,str(hits[0]))
    with ZipFile(path) as z,ZipFile(starter) as b:
        root=_docroot(z);bas=_docroot(b)
        bodyparas=root.xpath('.//w:body//w:p',namespaces=N)
        def _txt(r):return '\n'.join(''.join(p.xpath('.//w:t/text()',namespaces=N)) for p in r.xpath('.//w:p',namespaces=N))
        if typ=='word_first_page_header':
            sections=root.xpath('.//w:sectPr',namespaces=N)
            different=any(s.xpath('./w:titlePg',namespaces=N) for s in sections)
            headnames=_docparts(z,r'word/header\d+\.xml')
            found=any('INTEGRAL' in z.read(p).decode('utf8','ignore').upper() for p in headnames)
            # The built-in header design may not literally contain the word Integral.
            if not different:return pf(False,'Chưa bật Different First Page trong tài liệu.','differentFirstPage=1','off')
            if not headnames:return pf(False,'Chưa có đầu trang cho các trang tiếp theo.','header present','none')
            return maybe('Đã bật Different First Page và có Header, nhưng chưa xác minh chính xác mẫu Integral trong DOCX. Cần kiểm tra Word.')
        if typ=='word_line_multiple':
            num=args[0];paras=[p for p in bodyparas if _texts(p).strip() and not p.xpath('ancestor::w:tbl',namespaces=N)]
            # Resolve document defaults, basedOn paragraph styles, and direct properties.
            styles=xml(z,'word/styles.xml')
            stylemap={x.get(q('w','styleId')):x for x in styles.xpath('./w:style[@w:type="paragraph"]',namespaces=N)}
            default=next((x.get(q('w','styleId')) for x in stylemap.values() if x.get(q('w','default')) in ('1','true')), 'Normal')
            def props(p):
                v={q('w','line'):'240',q('w','lineRule'):'auto'}
                for item in styles.xpath('./w:docDefaults/w:pPrDefault/w:pPr/w:spacing',namespaces=N):v.update(item.attrib)
                ids=p.xpath('./w:pPr/w:pStyle/@w:val',namespaces=N);sid=ids[0] if ids else default
                chain=[];seen=set()
                while sid in stylemap and sid not in seen:
                    seen.add(sid);style=stylemap[sid];chain.append(style)
                    parent=style.xpath('./w:basedOn/@w:val',namespaces=N);sid=parent[0] if parent else None
                for style in reversed(chain):
                    for item in style.xpath('./w:pPr/w:spacing',namespaces=N):v.update(item.attrib)
                for item in p.xpath('./w:pPr/w:spacing',namespaces=N):v.update(item.attrib)
                return (v[q('w','line')],v[q('w','lineRule')])
            vals=[props(p) for p in paras];expected=round(float(num)*240)
            return pf(bool(vals) and all(abs(int(x)-expected)<=1 and mode=='auto' for x,mode in vals),f'Line spacing trực tiếp hoặc kế thừa: {vals[:8]}; yêu cầu {num} lines.',expected,vals[:8])
        if typ=='word_image_wrap':
            requested=args[0].lower();requested={'tight':'tight','square':'square'}[requested]
            wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
            cur=sum(len(root.xpath('.//*[local-name()="wrap'+requested.title()+'"]')) for _ in [0])
            prev=len(bas.xpath('.//*[local-name()="wrap'+requested.title()+'"]'))
            if cur==prev:return pf(False,f'Chưa phát hiện ảnh mới đổi Wrap Text thành {requested.title()}.',requested,str(cur))
            return pf(cur>prev,f'Số ảnh Wrap {requested.title()} từ {prev} đến {cur}',requested,cur)
        if typ=='word_endnotes_all':
            f=len(root.xpath('.//w:footnoteReference',namespaces=N));ef=len(root.xpath('.//w:endnoteReference',namespaces=N))
            before=len(bas.xpath('.//w:footnoteReference',namespaces=N))
            return pf(before>0 and f==0 and ef>=before,f'Footnotes cũ={before}; còn {f}; Endnotes={ef}.',f'0 footnotes, >= {before} endnotes',str((f,ef)))
        if typ=='word_tracked_changes_clean':
            changed=len(root.xpath('.//w:ins | .//w:del | .//w:rPrChange | .//w:pPrChange',namespaces=N))
            before=len(bas.xpath('.//w:ins | .//w:del | .//w:rPrChange | .//w:pPrChange',namespaces=N))
            if not before:return maybe('Tệp gốc không có dấu Track Changes để xác định thao tác.')
            return pf(changed==0,f'Track Changes còn lại: {changed}; trước={before}',0,changed)
        if typ=='word_table_merged_row':
            location,rowpos=args
            tables=root.xpath('.//w:tbl',namespaces=N);before_tables=bas.xpath('.//w:tbl',namespaces=N)
            def tops(t):
                rows=t.xpath('./w:tr',namespaces=N)
                if not rows:return None
                row=rows[int(rowpos)]
                return len(row.xpath('./w:tc',namespaces=N)),_texts(row)
            if len(tables)!=1 or len(before_tables)!=1:
                return maybe('Có nhiều bảng: cần xác định chính xác bảng đích trước khi chấm thao tác gộp.')
            for i,(t,bt) in enumerate(zip(tables,before_tables)):
                cur=tops(t);old=tops(bt)
                if cur and old and cur[0]==1 and old[0]>1:
                    return pf(True,f'Hàng bảng {i+1} đã gộp từ {old[0]} ô thành 1 ô.',1,cur[0])
            return pf(False,'Chưa tìm thấy hàng bảng được gộp toàn bộ thành một ô.',1,'not found')
        if typ=='word_inserted_image':
            filename=args[0];basename=Path(filename).name
            support_folder='W365_B1' if filename.lower()=='map.jpg' else 'W365_B3' if filename.lower()=='mountain.jpg' else 'W365_B2'
            support=Path(starter).parents[1]/'support'/support_folder/basename
            if not support.exists():return maybe('Không tìm thấy nguồn ảnh hoặc mô hình 3D để kiểm tra hash.')
            if support.suffix.lower() not in ('.png','.jpg','.jpeg'):
                return maybe('Chèn mô hình 3D cần kiểm tra trong Word; chỉ thấy ảnh xem trước trong DOCX là chưa đủ.')
            h=hashlib.sha256(support.read_bytes()).digest()
            matches=[p for p in z.namelist() if p.startswith('word/media/') and hashlib.sha256(z.read(p)).digest()==h]
            prior=[p for p in b.namelist() if p.startswith('word/media/') and hashlib.sha256(b.read(p)).digest()==h]
            if not matches:return maybe('Không tìm thấy byte ảnh nguyên gốc trong DOCX; Word có thể đã chuyển mã ảnh, cần so sánh ảnh đã chèn.')
            return pf(bool(matches) and not prior,f'Ảnh {filename} đã chèn từ tài nguyên chính xác, {len(matches)} file.',filename,matches)
        if typ=='word_resolved_comment':
            # Resolved state sometimes lives in commentsExtended.xml; absence is inconclusive.
            return maybe('Trạng thái Resolved của nhận xét cần đối chiếu bằng Microsoft Word.')
        if typ=='word_deleted_comment':
            fragment=args[0];old=b.read('word/comments.xml').decode('utf8','ignore') if 'word/comments.xml' in b.namelist() else ''
            now=z.read('word/comments.xml').decode('utf8','ignore') if 'word/comments.xml' in z.namelist() else ''
            if not old:return maybe('Tệp gốc không chứa nhận xét để so sánh.')
            # The comment's anchored text usually is not in comments.xml; confirm reduction of comments count.
            count=lambda txt:len(re.findall(r'<w:comment\b',txt))
            return pf(count(now)<count(old),f'Số comment: {count(old)} → {count(now)} (cần đối chiếu đúng comment gắn với {fragment}).','decreased',count(now))
        if typ=='word_landscape_section':
            rows=root.xpath('.//w:sectPr/w:pgSz',namespaces=N);old=bas.xpath('.//w:sectPr/w:pgSz',namespaces=N)
            changes=sum(1 for el in rows if _wprop(el,'orient')=='landscape')
            previous=sum(1 for el in old if _wprop(el,'orient')=='landscape')
            return pf(changes>previous,f'Số section Landscape từ {previous} lên {changes}; cần xác nhận section đích.', 'more landscape sections',changes)
        if typ=='word_table_width':
            width=args[0];tables=root.xpath('.//w:tbl',namespaces=N)
            widths=[]
            for table in tables:
                for row in table.xpath('./w:tr',namespaces=N):
                    for tc in row.xpath('./w:tc',namespaces=N):
                        cols=tc.xpath('./w:tcPr/w:tcW',namespaces=N)
                        if cols and _wprop(cols[0],'type')=='dxa':widths.append(int(_wprop(cols[0],'w'))/1440)
            return pf(any(abs(w-width)<.015 for w in widths),f'Độ rộng cột quan sát: {widths[:8]}; cần {width}"',width,widths[:8])
        if typ=='word_bibliography_source':
            tag=args[0];parts=['customXml/item1.xml','word/bibliography.xml']
            text=''.join(z.read(s).decode('utf8','ignore') for s in z.namelist() if 'bibliography' in s.lower() or s.startswith('customXml/item'))
            return pf(tag in text,f'Placeholder citation {tag!r} có trong tài liệu.' if tag in text else 'Chưa tìm được placeholder citation trong cấu trúc nguồn.',tag,tag in text)
        if typ=='word_image_alt':
            val=args[0];nodes=root.xpath('.//*[local-name()="docPr" or local-name()="cNvPr"]')
            obs=[n.get('descr','') for n in nodes]
            return pf(val in obs,f'Mô tả Alt Text trong các hình: {obs[:8]}',val,obs[:8])
        if typ=='word_page_border':
            points=args[0];nodes=root.xpath('.//w:sectPr/w:pgBorders/*',namespaces=N)
            valid=[n for n in nodes if n.get(q('w','val'))=='single' and abs(int(n.get(q('w','sz'),'0'))/8-float(points))<.1]
            return pf(len(valid)>=4,'Page Borders phải là Box bao quanh đủ 4 cạnh và Width=3pt.','box 3pt',len(valid))
        if typ=='word_remove_headers_watermarks':
            headers=[p for p in z.namelist() if p.startswith('word/header') and p.endswith('.xml')]
            footers=[p for p in z.namelist() if p.startswith('word/footer') and p.endswith('.xml')]
            refs=root.xpath('.//w:headerReference|.//w:footerReference',namespaces=N)
            water=[p for p in headers if 'watermark' in z.read(p).decode('utf8','ignore').lower()]
            return pf(not refs and not water,'Còn Header/Footer/Watermark reference: '+str(len(refs))+'/'+str(len(water)),0,str((len(refs),len(water))))
        if typ=='word_exact_last_paras':
            points=args[0];nonempty=[p for p in bodyparas if _texts(p).strip() and not p.xpath('ancestor::w:tbl',namespaces=N)]
            last=nonempty[-2:];obs=[]
            for p in last:
                space=p.xpath('./w:pPr/w:spacing',namespaces=N)
                obs.append(space[0].get(q('w','line')) if space else None)
            return pf(len(last)==2 and all(n is not None and int(n)==int(points)*20 for n in obs),f'Hai đoạn cuối Exactly {points} pt: {obs}',points,obs)
        if typ=='word_columns':
            count,inch=args;nodes=root.xpath('.//w:sectPr/w:cols',namespaces=N)
            valid=[n for n in nodes if int(n.get(q('w','num'),'1'))==count and abs(int(n.get(q('w','space'),'0'))/1440-inch)<.05]
            return pf(bool(valid),f'Columns={count} Spacing≈{inch} inch.',f'{count},{inch}',len(valid))
        if typ=='word_toc_added':
            content=z.read('word/document.xml').decode('utf8','ignore')
            basecontent=b.read('word/document.xml').decode('utf8','ignore')
            amount=content.count('TOC \\o');before=basecontent.count('TOC \\o')
            return pf(amount>before,f'Table of Contents field count {before} → {amount}.','new TOC',amount)
        if typ=='word_highlight_phrase':
            target,color=args;ps=[p for p in root.xpath('.//w:p',namespaces=N) if target in _texts(p)]
            if len(ps)!=1:return maybe('Không định vị duy nhất câu văn bản cần tô sáng.')
            runs=ps[0].xpath('.//w:r',namespaces=N)
            words=''; colors=[]
            for r in runs:
                txt=_texts(r);start=len(words);words+=txt
                hi=r.xpath('./w:rPr/w:highlight',namespaces=N)
                colors.extend([hi[0].get(q('w','val'),'') if hi else '']*len(txt))
            at=words.find(target)
            if at<0:return maybe('Target text runs are ambiguous.')
            selected=colors[at:at+len(target)]
            return pf(bool(selected) and all(x in (color,'brightGreen') for x in selected),f'Tô sáng {target}: {set(selected)}',color,set(selected))
        if typ=='word_shape' or typ=='word_shape_text':
            return maybe('Chưa thể xác nhận hình mới đúng loại, đúng vị trí và nội dung chỉ từ chuỗi văn bản trong DOCX.')
        if False:
            s=z.read('word/document.xml').decode('utf8','ignore');old=b.read('word/document.xml').decode('utf8','ignore')
            if typ=='word_shape_text':
                target=args[0];return pf(target in _txt(root) and target not in _txt(bas),f'Hình có chứa chữ mới {target}.',target, target in _txt(root))
            return pf(s.count('star8')>old.count('star8'),f'Số shape star8 tăng lên', 'new star8', s.count('star8'))
        if typ=='word_watermark':
            needle=args[0].lower();h=''.join(z.read(s).decode('utf8','ignore') for s in _docparts(z,r'word/header\d+\.xml')).lower()
            return pf(needle in h or needle.replace(' ','') in h,f'Watermark {needle}: '+str(needle in h),needle,needle in h)
        if typ=='word_source_year':
            year=str(args[0]);s=''.join(z.read(p).decode('utf8','ignore') for p in z.namelist() if p.startswith('customXml/') and p.endswith('.xml'))
            return pf(year in s,f'Năm trích dẫn {year} trong bibliography sources.',year,year in s)
        if typ=='word_table_style':
            req=args[0].replace(' ','').lower();styles=[]
            for table in root.xpath('.//w:tbl',namespaces=N):
                node=table.xpath('./w:tblPr/w:tblStyle',namespaces=N)
                if node:styles.append(_wprop(node[0],'val'))
            return pf(any(req in str(v).replace(' ','').lower() for v in styles),f'Table styles: {styles}',req,styles)
        if typ=='word_insert_text_from_doc':
            needle=args[0];p=Path(starter).parents[1]/'support'/'W365_B3'/needle
            if not p.is_file():return maybe(f'Không tìm thấy tệp tài nguyên {needle}.')
            from docx import Document
            source='\n'.join(n.text for n in Document(p).paragraphs if n.text.strip())
            after=_txt(root);before=_txt(bas)
            paragraphs=[n.text.strip() for n in Document(p).paragraphs if len(n.text.strip())>14]
            added=[t for t in paragraphs if t in after and t not in before]
            return pf(bool(paragraphs) and len(added)>=min(2,len(paragraphs)),f'Đã thêm {len(added)}/{len(paragraphs)} đoạn từ {needle}',len(paragraphs),len(added))
        if typ=='word_has_text':
            return maybe('Nội dung phải nằm trong SmartArt đúng vị trí; kiểm tra chữ trong toàn tài liệu là chưa đủ.')
        if False:
            target=args[0];s=_txt(root);bs=_txt(bas)
            return pf(target in s and target not in bs,f'Có văn bản {target} mới trong tài liệu.',target,target in s)
        if typ=='word_cover_text':
            return maybe('Cần xác minh trang bìa Banded và đúng Content Control, không chỉ tìm văn bản.')
        if False:
            required=args[0];s=_txt(root);bs=_txt(bas)
            return pf(all(t in s for t in required) and any(t not in bs for t in required),f'Cover Page chứa: {required}',required,[t in s for t in required])
        if typ=='word_bookmark_deleted_content':
            name=args[0];
            def range_text(rt):
                start=rt.xpath('.//w:bookmarkStart[@w:name=$s]',namespaces=N,s=name)
                if not start:return None
                pid=start[0].get(q('w','id'))
                end=rt.xpath('.//w:bookmarkEnd[@w:id=$i]',namespaces=N,i=pid)
                if not end:return None
                return ''.join(e.text or '' for e in start[0].itersiblings() if e is not end[0] for e in e.xpath('.//w:t',namespaces=N))
            a=range_text(root);before=range_text(bas)
            if before is None:return maybe('Không tìm thấy bookmark Forecast ở đề gốc.')
            return pf((a is None or not a.strip()) and bool(before.strip()),f'Đã xóa nội dung bookmark {name} nhưng không đánh giá vùng ngoài.',name,(a or '')[:40])
    return maybe('Không có phép chấm tự động an toàn cho yêu cầu này.')

# Detailed Excel evaluators without running Excel or modifying the workbook.
# For complex charts/number formatting, a single style or chart count is NOT enough proof.

def _xcell(book,sheet,address):return book.text(book.cell(sheet,address))
def _tables(bs,sheet):return bs.tables(sheet)
def _normalize_formula(f):return re.sub(r'\s+','',str(f or '')).replace('$','').upper().replace('_XLFN.','')
def _style_numfmt(book,sheet,ref):
    c=book.cell(sheet,ref);sty=book.style(c)
    return int(sty.get('numFmtId','0')) if sty is not None else None

def _chart_parts(bs):
    return [(p,xml(bs.z,p)) for p in sorted(bs.names) if re.fullmatch(r'xl/charts/chart\d+\.xml',p)]
def _chart_strings(root):return ' '.join(root.xpath('.//*[local-name()="t"]/text()'))
def _chart_list(bs):return _chart_parts(bs)
def _find_chart_for_sheet(bs,sheet):
    sh=bs.sheet(sheet)
    if not sh:return []
    ws,path,_=sh
    # traverse worksheet -> drawing relationships -> chart rels
    relpath=posixpath.join(posixpath.dirname(path),'_rels',posixpath.basename(path)+'.rels')
    rels=bs._rels(relpath)
    charts=[]
    for dr in ws.xpath('.//*[local-name()="drawing"]'):
        tid=dr.get(q('r','id'))
        target=rels.get(tid)
        if not target:continue
        drawing=bs.part(path,target)
        if drawing not in bs.names:continue
        dxml=xml(bs.z,drawing)
        drawing_rels=bs._rels(posixpath.join(posixpath.dirname(drawing),'_rels',posixpath.basename(drawing)+'.rels'))
        for el in dxml.xpath('.//*[local-name()="chart"]'):
            rid=el.get(q('r','id'));v=drawing_rels.get(rid)
            if v:
                part=bs.part(drawing,v)
                if part in bs.names:charts.append((part,xml(bs.z,part)))
    return charts

def excel_extra(path,starter,rule):
    typ,*args=rule
    a=ExcelBook(path);b=ExcelBook(starter)
    try:
        if typ=='excel_import':
            source_name,sheet,cell,any_sheet=args
            parent=Path(starter).parents[1]/'support'
            pack='X365_B3' if source_name=='TechGadgets.txt' and any_sheet else 'X365_B1'
            src=parent/pack/source_name
            if not src.is_file():return maybe('Không thể kiểm tra nguồn dữ liệu vì thiếu '+source_name)
            txt=src.read_text(encoding='utf-8-sig')
            rows=[r.split('\t') for r in txt.splitlines() if r.strip()]
            rows=[[x.strip().replace('$','').replace(',','') for x in row] for row in rows]
            if not rows:return maybe('Tệp nguồn không có dữ liệu.')
            targets=[sheet] if not any_sheet else [s.get('name') for s in a.sheetdefs if b.sheet(s.get('name')) is None]
            def match(s):
                if not s:return False
                good=0
                for ri,row in enumerate(rows,1):
                    for ci,w in enumerate(row):
                        col='';n=ci+1
                        while n:n,r=divmod(n-1,26);col=chr(65+r)+col
                        address=f'{col}{ri}'
                        now=_xcell(a,s,address)
                        if now is None:return False
                        actual=str(now).strip().replace('$','').replace(',','')
                        try:
                            eq=math.isclose(float(actual),float(w),abs_tol=.021)
                        except Exception:eq=actual.casefold()==w.casefold()
                        if not eq:return False
                        good+=1
                if any_sheet and not a.tables(s):return False
                return good>=len(rows)*len(rows[0])
            valid=any(match(s) for s in targets)
            return pf(valid,f'Dữ liệu {source_name}: {len(rows)} dòng; worksheet ứng viên {targets}.',f'full {len(rows)} rows',valid)
        if typ=='excel_if_exact':
            sheet,cell,source,limit,yes,no=args
            actual=_normalize_formula(a.formula(sheet,cell));old=_normalize_formula(b.formula(sheet,cell))
            expect=f'IF({source.upper()}>{limit},"{yes.upper()}","{no.upper()}")'
            return pf(actual==expect and actual!=old,f'IF at {sheet}!{cell}: {actual}; expected {expect}',expect,actual)
        if typ=='excel_upper_exact':
            sheet,cell,source=args
            actual=_normalize_formula(a.formula(sheet,cell));old=_normalize_formula(b.formula(sheet,cell))
            expected=f'UPPER({source.upper()})'
            return pf(actual==expected and actual!=old,f'UPPER at {sheet}!{cell}: {actual}; expected {expected}',expected,actual)
        if typ=='excel_formula_fullrange':
            sheet,dest,fn,header=args
            tbls=b.tables(sheet)
            if len(tbls)!=1:return maybe('Không xác định duy nhất bảng gốc cần tính '+header)
            tbl=tbls[0]
            cols=tbl.xpath('./x:tableColumns/x:tableColumn',namespaces=N)
            ci=next((i for i,col in enumerate(cols) if col.get('name','').lower()==header.lower()),None)
            if ci is None:return maybe('Không tìm thấy cột nguồn '+header)
            first,last=tbl.get('ref').split(':')
            left=''.join(re.findall('[A-Z]+',first));n=0
            for ch in left:n=n*26+ord(ch)-64
            n+=ci;src_col=''
            while n:n,r=divmod(n-1,26);src_col=chr(65+r)+src_col
            first_row=int(re.search(r'\d+',first).group())+1
            last_row=int(re.search(r'\d+',last).group())
            raw=_normalize_formula(a.formula(sheet,dest));old=_normalize_formula(b.formula(sheet,dest))
            exact=f'{src_col}{first_row}:{src_col}{last_row}'
            valid_source=(exact in raw or re.search(r'\b'+re.escape(src_col)+':'+re.escape(src_col)+r'\b',raw) is not None or (f'[{header}]'.upper() in raw))
            valid=(fn.upper()+'(' in raw and valid_source and raw!=old)
            return pf(valid,f'{sheet}!{dest}: công thức {raw}; cần {fn} trên toàn bộ {header} ({exact}).',f'{fn}({exact})',raw)
        if typ=='excel_grade_average':
            sheet,ref=args
            addrs=list(a.cells_in_range(sheet,ref));issues=[];changed=0
            for dest in addrs:
                row=re.search(r'\d+',dest).group()
                raw=_normalize_formula(a.formula(sheet,dest));old=_normalize_formula(b.formula(sheet,dest))
                source=f'C{row}:E{row}'
                # Accept table structured references spanning Assignment1 to Final Exam.
                correct=raw.startswith('AVERAGE(') and (source in raw or ('ASSIGNMENT' in raw and 'FINAL' in raw))
                if not correct:issues.append((dest,raw))
                if raw!=old:changed+=1
            return pf(not issues and changed>0,f'Average score: kiểm tra {len(addrs)} dòng, chưa đạt {issues[:3]}.',f'AVERAGE(Cr:Er), rows {ref}',str(issues[:4]))
        if typ=='excel_formula_cell':
            sheet,ref,fn,req=args;actual=_normalize_formula(a.formula(sheet,ref));origin=_normalize_formula(b.formula(sheet,ref))
            if not actual:return pf(False,f'Không có công thức tại {sheet}!{ref}',fn,'empty')
            fngood=bool(re.search(r'(^|[^A-Z])'+re.escape(fn.upper())+r'\(',actual)) if fn not in ('*','') else '*' in actual
            terms=all(str(t).upper() in actual for t in req)
            if fn=='COUNTBLANK' and not re.search(r'\w+\d+:\w+\d+',actual) and '[' not in actual:return maybe('COUNTBLANK thiếu vùng nguồn rõ ràng.')
            if fn in ('MAX','AVERAGE','MIN','SUM') and not (':' in actual or '[' in actual or any(r in actual for r in req)):
                return maybe('Hàm yêu cầu tính trên vùng dữ liệu, công thức chưa tham chiếu vùng rõ ràng.')
            return pf(bool(fngood and terms and actual!=origin),f'Công thức {sheet}!{ref}: {actual or "(trống)"}; yêu cầu {fn} {req}',f'{fn} {req}',actual)
        if typ=='excel_formula_span':
            sheet,ref,fn,terms=args
            addrs=list(a.cells_in_range(sheet,ref))
            diffs=[];invalid=[]
            for addr in addrs:
                f=_normalize_formula(a.formula(sheet,addr));old=_normalize_formula(b.formula(sheet,addr))
                if not f or not re.search(r'(^|[^A-Z])'+re.escape(fn.upper())+r'\(',f):invalid.append(addr)
                if f!=old:diffs.append(addr)
            return pf(bool(addrs) and not invalid and bool(diffs),f'Đã kiểm tra {len(addrs)} ô công thức {fn}; ô thiếu/sai: {invalid[:4]}',f'{fn} in {ref}',str(invalid[:8]))
        if typ=='excel_formula_header':
            sheet,header,fn,terms=args
            tables=a.tables(sheet)
            if len(tables)!=1:return maybe('Không xác định duy nhất bảng công thức theo cột '+header)
            tbl=tables[0];cols=tbl.xpath('./x:tableColumns/x:tableColumn',namespaces=N)
            cand=[i for i,c in enumerate(cols) if norm(c.get('name')).casefold()==str(header).casefold()]
            if len(cand)!=1:return maybe('Không tìm thấy duy nhất cột '+header+' trong Excel Table.')
            start,end=tbl.get('ref','').split(':');m=re.match(r'([A-Z]+)(\d+)',start);m2=re.match(r'([A-Z]+)(\d+)',end)
            basecol=0
            for ch in m.group(1):basecol=basecol*26+ord(ch)-64
            colnum=basecol+cand[0];col=''
            while colnum:colnum,r=divmod(colnum-1,26);col=chr(65+r)+col
            first=int(m.group(2))+1;last=int(m2.group(2))-(1 if tbl.get('totalsRowCount')=='1' else 0)
            if last<first:return maybe('Không tìm thấy dòng dữ liệu trong bảng.')
            formulas=[];invalid=[];changed=[]
            for r in range(first,last+1):
                addr=f'{col}{r}';f=_normalize_formula(a.formula(sheet,addr));old=_normalize_formula(b.formula(sheet,addr))
                formulas.append(f)
                valid=bool(f) and (('*' in f) if fn=='*' else (fn.upper()+'(' in f))
                valid=valid and all(str(t).upper().replace(' ','') in f for t in terms)
                if fn=='LEFT':valid=valid and bool(re.search(r',3\)',f))
                if fn=='PROPER':valid=valid and ('LASTNAME' in f and 'FIRSTNAME' in f and f.index('LASTNAME')<f.index('FIRSTNAME'))
                if not valid:invalid.append(addr)
                if f!=old:changed.append(addr)
            # For Excel shared column-calculated formulas, cells can be shared formula with a single anchor.
            if invalid:return pf(False,f'Cột {header}: có {len(invalid)} công thức chưa đạt / thiếu nguồn; ví dụ {invalid[:5]}',f'{fn} with {terms}',invalid[:5])
            return pf(bool(changed),f'Đã kiểm tra {len(formulas)} dòng của cột {header}. Thay đổi {len(changed)} công thức.',f'{fn} with {terms}',len(changed))
        if typ=='excel_chart_title_labels' or typ=='excel_chart_title':
            sheet=args[0];charts=_find_chart_for_sheet(a,sheet)
            if len(charts)!=1:return maybe(f'Không định vị duy nhất biểu đồ trên {sheet}.')
            rt=charts[0][1];c='http://schemas.openxmlformats.org/drawingml/2006/chart'
            if typ=='excel_chart_title_labels':
                have_title=bool(rt.xpath('.//c:chart/c:title',namespaces=N));positions=rt.xpath('.//c:dLbls/c:dLblPos',namespaces=N)
                observed=[n.get('val') for n in positions]
                return pf(have_title and 'outEnd' in observed, f'Chart Title={have_title}, Data Labels positions={observed}', 'title + outEnd',observed)
            wanted=args[1];titles=' '.join(rt.xpath('.//c:title//*[local-name()="t"]/text()',namespaces=N))
            return pf(wanted.casefold() in titles.casefold(),f'Chart Title: {titles}; cần {wanted}',wanted,titles)
        if typ=='excel_chart_style':
            sheet,style=args;charts=_find_chart_for_sheet(a,sheet)
            if len(charts)!=1:return maybe('Không xác định duy nhất chart on sheet '+sheet)
            ns_c='http://schemas.openxmlformats.org/drawingml/2006/chart'
            roots=charts[0][1]
            obs=[e.get('val') for e in roots.xpath('.//*[local-name()="style"]')]
            return pf(str(style) in obs,f'Chart Style: {obs}; cần {style}',style,obs)
        if typ=='excel_chart_type':
            sheet,kind=args;now=_find_chart_for_sheet(a,sheet);old=_find_chart_for_sheet(b,sheet)
            if not now:return pf(False,'Không tìm thấy biểu đồ cần tạo/đổi trên '+sheet,kind,'none')
            chart=now[0][1]
            if kind=='pie':valid=bool(chart.xpath('.//*[local-name()="pieChart"]'))
            elif kind=='bar_col':valid=bool(chart.xpath('.//*[local-name()="barChart"]/*[local-name()="barDir" and @val="col"]'))
            else:valid=False
            oldt=bool(old and (old[0][1].xpath('.//*[local-name()="pieChart"]') if kind=='pie' else old[0][1].xpath('.//*[local-name()="barChart"]')))
            return pf(valid and not oldt,f'Kiểu biểu đồ {kind}; có thay đổi từ đề gốc {not oldt}.',kind,valid)
        if typ=='excel_chart_add_series':
            sheet,label=args;now=_find_chart_for_sheet(a,sheet);old=_find_chart_for_sheet(b,sheet)
            if not now or not old:return maybe('Không xác định chart nguồn để so sánh thêm series.')
            cur=now[0][1];prior=old[0][1]
            cs=cur.xpath('.//*[local-name()="ser"]');bs=prior.xpath('.//*[local-name()="ser"]')
            return pf(len(cs)>len(bs) and label.casefold() in _chart_strings(cur).casefold(),f'Số series {len(bs)} → {len(cs)}; cần {label}',label,len(cs))
        if typ=='excel_chart_axis_title':
            label=args[0];s=' '.join(_chart_strings(rt) for _,rt in _chart_list(a))
            before=' '.join(_chart_strings(rt) for _,rt in _chart_list(b))
            return pf(label in s and (label not in before or s!=before),f'Axis title {label!r} có trong biểu đồ.',label,label in s)
        if typ=='excel_chart_legend':
            sheet,need=args;charts=_chart_list(a) if sheet=='Result' else _find_chart_for_sheet(a,sheet)
            if not charts:return maybe('Không tìm thấy biểu đồ để kiểm tra legend.')
            obs=[bool(c.xpath('.//*[local-name()="legend"]')) for _,c in charts]
            return pf(all(x==need for x in obs),f'Chart Legend states={obs}',need,obs)
        if typ=='excel_chart_switch_series':
            sheet=args[0];charts=_find_chart_for_sheet(a,sheet);before=_find_chart_for_sheet(b,sheet)
            if not charts or not before:return maybe('Không xác định duy nhất chart nguồn để đối chiếu Switch Row/Column.')
            def series(chart):return [str(e.get('val','')) for e in chart.xpath('.//*[local-name()="c:f" or local-name()="f"]')]
            now=series(charts[0][1]);old=series(before[0][1])
            return pf(bool(now) and now!=old,f'Nguồn dữ liệu biểu đồ đã thay đổi; cần kiểm tra chiều hàng/cột.', 'switched',str(now[:4]))
        if typ=='excel_cf_greater':
            sheet,ref,val=args;sh=a.sheet(sheet)
            if sh is None:return maybe('Không có sheet '+sheet)
            rules=[]
            for cf in sh[0].xpath('.//x:conditionalFormatting',namespaces=N):
                if ref.replace('$','') not in (cf.get('sqref','').replace('$','')):continue
                for rule in cf.xpath('./x:cfRule',namespaces=N):
                    formula=' '.join(rule.xpath('./x:formula/text()',namespaces=N))
                    rules.append((rule.get('operator'),formula,rule.get('dxfId')))
            good=any(op=='greaterThan' and float(f.replace(',',''))==val and dxf is not None for op,f,dxf in rules if f.replace(',','').isdigit())
            return pf(good,f'CF {sheet}!{ref} rules: {rules}',val,rules)
        if typ=='excel_iconset':
            sheet,header,kind=args;sh=a.sheet(sheet)
            if sh is None:return maybe('Không có sheet '+sheet)
            observed=[]
            for n in sh[0].xpath('.//*[local-name()="iconSet"]'):
                observed.append(n.get('iconSet'))
            return pf(any(x and '3TrafficLights' in x for x in observed),f'IconSets: {observed}',kind,observed)
        if typ=='excel_num_format':
            sheet,ref,dec=args;fmtids=[_style_numfmt(a,sheet,addr) for addr in a.cells_in_range(sheet,ref)]
            # Built-in number format 2 has two decimals, but other custom formats are valid.
            if not fmtids:return maybe('Vùng ô không tồn tại.')
            custom=a.styles.xpath('./x:numFmts/x:numFmt',namespaces=N) if a.styles is not None else []
            styles={int(x.get('numFmtId')):x.get('formatCode','') for x in custom}
            def meets(fmt):
                if fmt is None:return False
                if dec==2 and fmt==2:return True
                if dec==0 and fmt in (1,3,4):return True
                if fmt not in styles:return False
                code=styles[fmt].split(';')[0].strip()
                decimals=len(re.search(r'\.(0+)',code).group(1)) if re.search(r'\.(0+)',code) else 0
                return decimals==dec
            return pf(all(meets(v) for v in fmtids),f'Number Format IDs: {fmtids[:10]} → {[styles.get(x,x) for x in fmtids[:4]]}',dec,fmtids[:8])
        if typ=='excel_num_format_header':
            sheet,header,dec=args
            # Determine data column based on exact table header.
            tbls=a.tables(sheet)
            if len(tbls)!=1:return maybe('Không tìm thấy duy nhất bảng cần định dạng.')
            tbl=tbls[0];cols=tbl.xpath('./x:tableColumns/x:tableColumn',namespaces=N)
            ci=next((i for i,c in enumerate(cols) if c.get('name','').casefold()==header.casefold()),None)
            if ci is None:return maybe('Không tìm thấy cột '+header)
            rng=tbl.get('ref');first,last=rng.split(':');colnum=re.match('[A-Z]+',first).group()
            idx=0
            for ch in colnum:idx=idx*26+ord(ch)-64
            idx+=ci;out=''
            while idx:idx,r=divmod(idx-1,26);out=chr(65+r)+out
            firstrow=int(re.search(r'\d+',first).group())+1;lastrow=int(re.search(r'\d+',last).group())
            return excel_extra(path,starter,('excel_num_format',sheet,f'{out}{firstrow}:{out}{lastrow}',dec))
        if typ=='excel_cell_style':
            sheet,cell,style=args;s=a.style(a.cell(sheet,cell));base=b.style(b.cell(sheet,cell))
            if s is None or a.styles is None:return maybe('Không đọc được Cell Style')
            # xfId points to cellStyleXfs; match named style through cellStyles.
            xf=s.get('xfId');names=[x.get('name') for x in a.styles.xpath('./x:cellStyles/x:cellStyle',namespaces=N) if x.get('xfId')==xf]
            valid=any(style.lower().replace(' ','') in x.lower().replace(' ','') for x in names if x)
            return pf(valid and (base is None or base.get('xfId')!=xf),f'Cell Style {sheet}!{cell}: {names}',style,names)
        if typ=='excel_sparkline_rows' or typ=='excel_sparkline_single' or typ=='excel_fill_sparklines':
            sheet=args[0];sh=a.sheet(sheet)
            if sh is None:return maybe('Không có worksheet '+sheet)
            groups=sh[0].xpath('.//*[local-name()="sparklineGroup"]')
            records=[]
            for group in groups:
                for s in group.xpath('.//*[local-name()="sparkline"]'):
                    f=s.xpath('.//*[local-name()="f"]');ref=s.xpath('.//*[local-name()="sqref"]')
                    records.append((group.get('type','line').lower(),''.join(f[0].itertext()).replace('$','') if f else '', ''.join(ref[0].itertext()).replace('$','') if ref else ''))
            if typ=='excel_sparkline_rows':
                _,stype,r1,r2,dest,src1,src2=args
                wanted={f'{dest}{i}':f'{src1}{i}:{src2}{i}' for i in range(r1,r2+1)}
                failed=[k for k,v in wanted.items() if not any(tp==stype and d.split('!')[-1]==k and v in f for tp,f,d in records)]
                return pf(not failed,f'Sparkline {len(records)}; missing {failed}',f'{len(wanted)} {stype}',records[:5])
            if typ=='excel_sparkline_single':
                _,target,source,stype=args
                valid=any(typ==stype and d.split('!')[-1]==target and source in f for typ,f,d in records)
                return pf(valid,f'Sparkline {target} từ {source}; observed {records}',f'{stype}:{target}:{source}',records[:4])
            # fill all originally vacant Trend rows, where existing sample sparkline must not trigger PASS
            baseline=b.sheet(sheet)
            existing=baseline[0].xpath('.//*[local-name()="sparkline"]') if baseline else []
            valid=len(records)>len(existing) and len(records)>=4
            return pf(valid,f'Sparkline mẫu: {len(existing)}; hiện tại {len(records)}.',f'expanded > {len(existing)}',len(records))
        if typ=='excel_insert_col_A':
            sheet=args[0];sa=a.sheet(sheet);sb=b.sheet(sheet)
            if not sa or not sb:return maybe('Thiếu trang tính so sánh.')
            bval=_xcell(b,sheet,'A1');newval=_xcell(a,sheet,'B1');a1=_xcell(a,sheet,'A1')
            return pf(bval==newval and (a1 is None or a1=='') and bval is not None,f'A1 gốc={bval}, B1 mới={newval}, A1 mới={a1}', 'insert A',str((a1,newval)))
        if typ=='excel_split_exact':
            sheet,top=args;s=a.sheet(sheet)
            if not s:return maybe('Thiếu worksheet '+sheet)
            panes=s[0].xpath('.//x:sheetViews/x:sheetView/x:pane',namespaces=N)
            if not panes:return pf(False,'Chưa Split worksheet.','split at '+top,'none')
            el=panes[0];state=el.get('state','');left=el.get('topLeftCell','')
            return pf(state not in ('frozen','frozenSplit') and (top==left or left.endswith('7')),
                      f'Split: state={state}, topLeftCell={left}',f'split at {top}',str(el.attrib))
        if typ=='excel_delete_col_J':
            sheet=args[0];s=a.sheet(sheet);bs=b.sheet(sheet)
            if not s or not bs:return maybe('Thiếu sheet '+sheet)
            # Detect shift from preexisting K header to current J header.
            old=_xcell(b,sheet,'K1');now=_xcell(a,sheet,'J1')
            if old is None:return maybe('Không định vị chắc chắn dữ liệu sau cột J ở đề gốc.')
            return pf(old==now,'Đã xóa cột J, nội dung cột K cũ dịch sang J.',old,now)
        if typ=='excel_rename_sheet_color':
            old,new,color=args
            before=b.sheet(old);now=a.sheet(new)
            if before is None or now is None or a.sheet(old) is not None:return pf(False,f'Chưa đổi tên {old} thành {new}.',new,'not found')
            col=now[0].xpath('./x:sheetPr/x:tabColor',namespaces=N)
            return pf(bool(col),f'Tab color của sheet {new}: '+str(col[0].attrib if col else None),color,str(col[0].attrib if col else ''))
        if typ=='excel_hyperlink':
            sheet,cell,label,target=args;s=a.sheet(sheet)
            if not s:return maybe('Không có sheet '+sheet)
            ss=s[0];links=ss.xpath('.//x:hyperlink[@ref=$k]',namespaces=N,k=cell)
            if not links:return pf(False,f'Chưa gắn hyperlink tại {sheet}!{cell}.',target,'none')
            text=_xcell(a,sheet,cell)
            if str(text).strip()!=label:return pf(False,f'Text {sheet}!{cell} = {text}; cần {label}',label,text)
            # Inspect rels for hyperlink destination.
            path=s[1];rel=posixpath.join(posixpath.dirname(path),'_rels',posixpath.basename(path)+'.rels')
            rels=a._rels(rel)
            links_to=[rels.get(e.get(q('r','id'))) for e in links]
            return pf(any(str(x).rstrip('/')==target.rstrip('/') for x in links_to),f'Hyperlink target: {links_to}',target,links_to)
        if typ=='excel_filter_above_avg':
            sheet,header=args;tables=a.tables(sheet)
            if len(tables)!=1:return maybe('Không tìm thấy duy nhất Table được lọc.')
            tbl=tables[0];cols=tbl.xpath('./x:tableColumns/x:tableColumn',namespaces=N)
            colidx=next((i for i,c in enumerate(cols) if c.get('name','').casefold()==header.casefold()),None)
            if colidx is None:return maybe('Không có cột '+header)
            dy=tbl.xpath('.//x:filterColumn[@colId=$idx]//x:dynamicFilter',namespaces=N,idx=str(colidx))
            vals=[n.get('type') for n in dy]
            return pf('aboveAverage' in vals,f'AutoFilter dynamic type {vals}', 'aboveAverage',vals)
        if typ=='excel_remove_duplicates':
            sheet,key=args;ta=a.tables(sheet);tb=b.tables(sheet)
            if len(ta)!=1 or len(tb)!=1:return maybe('Không tìm thấy duy nhất Table để so sánh loại trùng.')
            def records(book,table):
                start,end=table.get('ref').split(':');m=re.match(r'([A-Z]+)(\d+)',start);m2=re.match(r'([A-Z]+)(\d+)',end)
                cols=[c.get('name') for c in table.xpath('./x:tableColumns/x:tableColumn',namespaces=N)];ci=cols.index(key) if key in cols else -1
                if ci<0:return None
                first_num=0
                for ch in m.group(1):first_num=first_num*26+ord(ch)-64
                last_num=0
                for ch in m2.group(1):last_num=last_num*26+ord(ch)-64
                rows=[]
                for nr in range(int(m.group(2))+1,int(m2.group(2))+1):
                    vals=[]
                    for col_idx in range(first_num,last_num+1):
                        n=col_idx;s=''
                        while n:n,r=divmod(n-1,26);s=chr(65+r)+s
                        vals.append(_xcell(book,sheet,f'{s}{nr}'))
                    rows.append(vals)
                return rows,ci
            before=records(b,tb[0]);now=records(a,ta[0]);
            if before is None or now is None:return maybe('Không tìm thấy cột '+key)
            expected=[];seen=set()
            for row in before[0]:
                val=str(row[before[1]] or '').casefold()
                if val not in seen:expected.append(row);seen.add(val)
            valid=expected==now[0] and len(before[0])>len(expected)
            return pf(valid,f'Remove Duplicates {key}: {len(before[0])} → {len(now[0])} bản ghi; cần {len(expected)}.',len(expected),len(now[0]))
    finally:
        a.close();b.close()
    return maybe('Chưa có tiêu chí chấm Excel đủ chặt.')


def check(path,starter,task):
    identity=task.get('id')
    from .wrap_v15 import check as check_wrap_v15
    wrapped=check_wrap_v15(path,starter,identity)
    if wrapped is not None:return wrapped
    from .grading_v14_2 import check as check_v14_2
    enhanced=check_v14_2(path,starter,identity)
    if enhanced is not None:
        return enhanced
    from .strict_rubrics import check_addon
    extended=check_addon(path,starter,identity)
    if extended is not None:
        return extended
    rubric=R.get(identity)
    if rubric is None:
        vi=task.get('vi','');kind='Word' if identity.startswith('W') else 'Excel'
        return review('Task này chưa có phép kiểm tra tự động đã được nghiệm thu; xem Gợi ý và kết quả mong đợi, lưu tài liệu cho giảng viên xác nhận.\n'+vi,
                      'This task needs a validated Office reference. Follow the guide and save the work for instructor review.')
    if rubric[0] in CORE_TYPES:
        return evaluate(path,starter,rubric)
    if identity.startswith('W365_'):
        return word_extra(path,starter,rubric)
    if identity.startswith('X365_'):
        return excel_extra(path,starter,rubric)
    return maybe('Unknown task type')

# New independently reviewed task mappings (the old missing-task fallback is not used).
from .strict_rubrics import ADDONS
R.update({task_id:('strict_v14_1',name) for task_id,name in ADDONS.items()})
