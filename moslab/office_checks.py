"""Strict OOXML graders.  Unknown/ambiguous representations yield REVIEW, not false FAIL.

Use absolute sheet/task identities and compare starter to student file. Offline checker
never executes macros and never accesses the student network credentials.
"""
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from zipfile import ZipFile
from lxml import etree
import re, posixpath, math
from .grade import result,review

N={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
   'a':'http://schemas.openxmlformats.org/drawingml/2006/main',
   'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
   'p':'http://schemas.openxmlformats.org/presentationml/2006/main',
   'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
   'rel':'http://schemas.openxmlformats.org/package/2006/relationships',
   'c':'http://schemas.openxmlformats.org/drawingml/2006/chart',
   'cp':'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
   'dc':'http://purl.org/dc/elements/1.1/'}
def q(prefix,name):return '{'+N[prefix]+'}'+name
def xml(z,name):return etree.fromstring(z.read(name))
def norm(s):return re.sub(r'\s+',' ',str(s or '')).strip()
def passfail(ok,msg,expected='',actual=''):
    return result(bool(ok),msg,msg,expected,actual)
def maybe(msg):return review(msg,msg)
def copyfile(path):return ZipFile(path)
def core_value(p,key):
    with ZipFile(p) as z:
        if 'docProps/core.xml' not in z.namelist():return None
        r=xml(z,'docProps/core.xml')
        e=r.find(q('dc',key)) if key in ('title','subject') else r.find(q('cp',key))
        return (e.text or '') if e is not None else ''
def doc_body_paragraphs(z,scope):
    root=xml(z,'word/document.xml')
    for p in root.xpath('.//w:p',namespaces=N):
        in_table=bool(p.xpath('ancestor::w:tbl',namespaces=N))
        if scope=='table' and not in_table:continue
        if scope=='non_table' and in_table:continue
        # A single visible paragraph may have multiple runs and be split by tracked changes.
        texts=p.xpath('.//w:t/text()',namespaces=N)
        yield ''.join(texts)
def docx_check(path,starter,rule):
    typ,*r=rule
    if typ=='word_replace':
        old,new,scope=r
        with ZipFile(path) as z,ZipFile(starter) as baseline:
            ps=list(doc_body_paragraphs(z,scope));bp=list(doc_body_paragraphs(baseline,scope))
            before='\n'.join(bp);after='\n'.join(ps)
            old_n=len(re.findall(re.escape(old),before,flags=re.I));now_old=len(re.findall(re.escape(old),after,flags=re.I))
            new_n=len(re.findall(re.escape(new),after,flags=re.I));new_before=len(re.findall(re.escape(new),before,flags=re.I))
            if old_n==0:return maybe('Không tìm thấy chuỗi gốc trong đúng phạm vi của đề; cần đối chiếu bản mẫu.')
            ok=now_old==0 and new_n-new_before>=old_n
            if scope=='table':
                before_outer='\n'.join(doc_body_paragraphs(baseline,'non_table'))
                after_outer='\n'.join(doc_body_paragraphs(z,'non_table'))
                # Other tasks can modify unrelated paragraphs; only protect this specific term.
                ok=ok and len(re.findall(re.escape(old),before_outer,flags=re.I))==len(re.findall(re.escape(old),after_outer,flags=re.I))
            return passfail(ok,f'Văn bản cần thay: {old!r} → {new!r}; còn {now_old} chuỗi cũ, thêm {new_n-new_before} chuỗi mới.',f'{old}→{new}',f'old={now_old},new_delta={new_n-new_before}')
    with ZipFile(path) as z,ZipFile(starter) as base:
        root=xml(z,'word/document.xml');broot=xml(base,'word/document.xml')
        if typ=='word_sort_table':
            name,header=r
            from docx import Document
            doc=Document(path);baseline=Document(starter)
            def choose(d):
                matches=[]
                for tbl in d.tables:
                    rows=[[norm(c.text) for c in row.cells] for row in tbl.rows]
                    if any(name.casefold() in ' '.join(x).casefold() for x in rows) or (rows and header in rows[0]):matches.append(rows)
                return matches
            tables=choose(doc);oldtables=choose(baseline)
            if len(tables)!=1 or len(oldtables)!=1:return maybe('Không xác định duy nhất bảng cần sắp xếp.')
            data=tables[0];old=oldtables[0]
            hdr=next((i for i,row in enumerate(data) if header in row),None)
            if hdr is None:return maybe('Không tìm thấy cột sắp xếp trong bảng.')
            idx=data[hdr].index(header)
            if len(data)!=len(old):return maybe('Số dòng trong bảng đã thay đổi, cần giảng viên xem.')
            vals=[row[idx].casefold() for row in data[hdr+1:] if len(row)>idx]
            same=Counter(tuple(row) for row in data[hdr+1:])==Counter(tuple(row) for row in old[hdr+1:])
            return passfail(same and vals==sorted(vals),f'Sắp xếp {header} tăng dần; bảo toàn {len(data)-hdr-1} dòng.', 'ascending',str(vals[:6]))
        if typ=='word_char_style':
            target,expected=r;hits=[]
            for p in root.xpath('.//w:p',namespaces=N):
                if target not in ''.join(p.xpath('.//w:t/text()',namespaces=N)):continue
                for run in p.xpath('.//w:r',namespaces=N):
                    content=''.join(run.xpath('.//w:t/text()',namespaces=N))
                    if content and content in target:
                        sty=run.xpath('./w:rPr/w:rStyle',namespaces=N)
                        hits.append(sty[0].get(q('w','val'),'') if sty else '')
            if not hits:return maybe('Không thể định vị chính xác các phần chữ trong đoạn cần áp dụng style.')
            ok=all(expected.casefold()==v.replace(' ','').casefold() for v in hits)
            return passfail(ok,f'Kiểu ký tự {target}: {hits}; cần {expected}',expected,str(hits))
        if typ=='word_symbol_after':
            anchor,symbol=r
            lines=list(doc_body_paragraphs(z,'body'))
            matches=[line for line in lines if anchor in line]
            good=any(re.search(re.escape(anchor)+r'\s*'+re.escape(symbol),line) for line in matches)
            return passfail(good,f'Ký hiệu {symbol} phải nằm ngay sau {anchor}',anchor+symbol,str(matches[:2]))
        if typ=='word_mirror_margins':
            if 'word/settings.xml' not in z.namelist():return maybe('Không đọc được tùy chọn lề đối xứng.')
            st=xml(z,'word/settings.xml');el=st.xpath('.//w:mirrorMargins',namespaces=N)
            return passfail(bool(el and el[0].get(q('w','val'),'1') not in ('0','false')),'Mirror Margins đã bật.','mirrorMargins=1',str(bool(el)))
        if typ=='word_header_text':
            target=r[0]
            paths=[name for name in z.namelist() if re.fullmatch(r'word/header[0-9]+\.xml',name)]
            texts=[' '.join(xml(z,name).xpath('.//w:t/text()',namespaces=N)) for name in paths]
            return passfail(any(target in s for s in texts),f'Nội dung đầu trang: {target}',target,str(texts)[:200])
        if typ=='word_table_cell_spacing':
            value=r[0];tables=root.xpath('.//w:tbl',namespaces=N)
            if not tables:return maybe('Không có bảng cần kiểm tra.')
            vals=[]
            for table in tables[:1]:
                el=table.xpath('./w:tblPr/w:tblCellSpacing',namespaces=N)
                vals.append(float(el[0].get(q('w','w')))/1440 if el and el[0].get(q('w','w')) else None)
            return passfail(any(v is not None and abs(v-value)<.01 for v in vals),f'Khoảng cách ô: {vals}; cần {value} inch',str(value),str(vals))
        if typ=='word_footnote':
            text=r[0]
            if 'word/footnotes.xml' not in z.namelist():return passfail(False,'Chưa có tệp cước chú trong tài liệu.')
            fn=xml(z,'word/footnotes.xml');obs=[''.join(el.xpath('.//w:t/text()',namespaces=N)) for el in fn.xpath('.//w:footnote',namespaces=N)]
            return passfail(text in obs,f'Footnote cần chứa chính xác: {text}',text,str(obs[-2:]))
        if typ=='word_line_spacing':
            lines=r[0];wanted=round(lines*240)
            paras=root.xpath('.//w:body//w:p[not(ancestor::w:tbl)]',namespaces=N)
            nonempty=[p for p in paras if norm(''.join(p.xpath('.//w:t/text()',namespaces=N)))]
            vals=[]
            for p in nonempty:
                el=p.xpath('./w:pPr/w:spacing',namespaces=N)
                vals.append(int(el[0].get(q('w','line'),'-1')) if el else -1)
            if not vals:return maybe('Không có nội dung văn bản để kiểm tra.')
            # Many Word styles inherit spacing; do not claim the entire document has
            # the setting unless every paragraph has a direct, matching line value.
            if -1 in vals:return maybe('Một số đoạn kế thừa khoảng cách dòng từ Styles; cần kiểm tra trực tiếp trong Word.')
            return passfail(all(abs(v-wanted)<=1 for v in vals),f'Khoảng cách dòng được lưu: {set(vals)}; yêu cầu {wanted}',str(wanted),str(set(vals)))
        if typ=='word_bookmark':
            name=r[0];found=root.xpath('.//w:bookmarkStart[@w:name=$name]',namespaces=N,name=name)
            return passfail(bool(found),f'Bookmark cần tồn tại: {name}; tìm thấy {len(found)}.',name,str(len(found)))
        if typ=='word_add_text':
            target=r[0];s='\n'.join(doc_body_paragraphs(z,'body'));bs='\n'.join(doc_body_paragraphs(base,'body'))
            return maybe('Văn bản thêm đã có sẵn trong tệp mẫu.') if target in bs else passfail(target in s,f'Tìm văn bản mới: {target}',target, 'found' if target in s else 'missing')
        if typ=='word_margins':
            top,bottom,left,right=r
            sect=root.xpath('.//w:sectPr/w:pgMar',namespaces=N)
            if not sect:return maybe('Không thể đọc lề trang từ tài liệu.')
            expect={'top':top,'bottom':bottom,'left':left,'right':right}
            vals=[]
            for el in sect:
                found={k:int(el.get(q('w',k)))/1440 if el.get(q('w',k)) else None for k in expect}
                vals.append(found)
            ok=all(all(v is not None and abs(v-value)<0.012 for k,value in expect.items() for v in [a[k]]) for a in vals)
            return passfail(ok,f'Lề trang cần {expect} inch; quan sát {vals}',str(expect),str(vals))
        if typ=='word_repeat_header':
            tbls=root.xpath('.//w:tbl',namespaces=N)
            if not tbls:return maybe('Tài liệu không có bảng để kiểm tra hàng tiêu đề.')
            flags=[]
            for table in tbls:
                top=table.xpath('./w:tr[1]/w:trPr/w:tblHeader',namespaces=N)
                flags.append(bool(top and top[0].get(q('w','val'),'1') not in ('0','false','off')))
            bflags=[bool(table.xpath('./w:tr[1]/w:trPr/w:tblHeader',namespaces=N)) for table in broot.xpath('.//w:tbl',namespaces=N)]
            if all(bflags):return maybe('Tệp gốc đã có lặp tiêu đề bảng; không nhận diện được thao tác mới.')
            return passfail(any(a and not b for a,b in zip(flags,bflags)),f'Lặp lại hàng đầu bảng: {flags}', 'tblHeader',str(flags))
        if typ=='word_first_indent':
            prefix,inch=r
            matches=[]
            for p in root.xpath('.//w:p',namespaces=N):
                if norm(''.join(p.xpath('.//w:t/text()',namespaces=N))).startswith(prefix):
                    el=p.find('./w:pPr/w:ind',namespaces=N)
                    matches.append(float(el.get(q('w','firstLine')))/1440 if el is not None and el.get(q('w','firstLine')) else None)
            if len(matches)!=1:return maybe('Không xác định duy nhất đoạn cần thụt lề.')
            return passfail(matches[0] is not None and abs(matches[0]-inch)<.013,f'Thụt đầu dòng {prefix}: {matches[0]} inch, cần {inch}',str(inch),str(matches[0]))
        if typ=='word_table_alt':
            title,desc=r;found=[]
            for t in root.xpath('.//w:tbl',namespaces=N):
                cap=t.find('./w:tblPr/w:tblCaption',namespaces=N)
                d=t.find('./w:tblPr/w:tblDescription',namespaces=N)
                found.append(((cap.get(q('w','val')) if cap is not None else '') or '',
                              (d.get(q('w','val')) if d is not None else '') or ''))
            return passfail((title,desc) in found,f'Alt Text của bảng: Title={title!r}; Description={desc!r}',f'{title}|{desc}',str(found)[:200])
        if typ=='word_table_new':
            rows,cols,text1,text2=r
            def tables(rt):
                result=[]
                for t in rt.xpath('.//w:tbl',namespaces=N):
                    trs=t.xpath('./w:tr',namespaces=N)
                    if len(trs)==rows and trs and all(len(tr.xpath('./w:tc',namespaces=N))==cols for tr in trs):
                        content=' '.join(t.xpath('.//w:t/text()',namespaces=N));result.append(content)
                return result
            current=tables(root);previous=tables(broot)
            remaining=Counter(current)-Counter(previous)
            ok=any((text1 is None or text1 in s) and (text2 is None or text2 in s) for s in remaining.elements())
            return passfail(ok,f'Bảng mới {rows} hàng × {cols} cột; văn bản đầu bảng {text1}, {text2}',f'{rows}x{cols}',str(len(remaining)))
        if typ=='word_section_type':
            requested=r[0]
            def secttypes(rt):
                return Counter(t.get(q('w','val'),'nextPage') for t in rt.xpath('.//w:sectPr/w:type',namespaces=N))
            before=secttypes(broot);after=secttypes(root)
            return passfail(after[requested]>before[requested],f'Ngắt phần kiểu {requested}: {before[requested]} → {after[requested]}',requested,str(after[requested]))
    return maybe('Chưa có bộ kiểm tra xác thực cho thao tác Word này.')

class ExcelBook:
    def __init__(self,p):
        self.z=ZipFile(p);self.names=set(self.z.namelist())
        self.wb=xml(self.z,'xl/workbook.xml');self.rels=self._rels('xl/_rels/workbook.xml.rels')
        self.sheetdefs=self.wb.xpath('.//x:sheet',namespaces=N)
        self.styles=xml(self.z,'xl/styles.xml') if 'xl/styles.xml' in self.names else None
        self._cache={}
    def close(self):self.z.close()
    def _rels(self,part):
        return {r.get('Id'):r.get('Target') for r in xml(self.z,part)} if part in self.names else {}
    def part(self,base,target):
        return target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(base),target))
    def sheet(self,name):
        if name in self._cache:return self._cache[name]
        s=next((s for s in self.sheetdefs if re.sub(r'\s+','',s.get('name','')).casefold()==re.sub(r'\s+','',name).casefold()),None)
        if s is None:return None
        target=self.rels.get(s.get(q('r','id')))
        if target is None:return None
        path=self.part('xl/workbook.xml',target)
        if path not in self.names:return None
        root=xml(self.z,path)
        self._cache[name]=(root,path,s)
        return self._cache[name]
    def cell(self, sheet,ref):
        s=self.sheet(sheet)
        if s is None:return None
        nodes=s[0].xpath('.//x:sheetData/x:row/x:c[@r=$ref]',namespaces=N,ref=ref)
        return nodes[0] if nodes else None
    def cells_in_range(self, sheet, ref):
        import re
        a,b=ref.split(':') if ':' in ref else (ref,ref)
        def col(s):
            n=0
            for c in s:n=n*26+ord(c)-64
            return n
        ax,ay=re.fullmatch(r'([A-Z]+)([0-9]+)',a).groups();bx,by=re.fullmatch(r'([A-Z]+)([0-9]+)',b).groups()
        for row in range(int(ay),int(by)+1):
            for ix in range(col(ax),col(bx)+1):
                num=ix;letters=''
                while num:num,rem=divmod(num-1,26);letters=chr(65+rem)+letters
                yield letters+str(row)
    def style(self,cell):
        if cell is None or self.styles is None:return None
        sid=int(cell.get('s','0'))
        xfs=self.styles.find('x:cellXfs',namespaces=N)
        return xfs[sid] if xfs is not None and sid<len(xfs) else None
    def formula(self, sheet,ref):
        c=self.cell(sheet,ref)
        return c.findtext('x:f',default='',namespaces=N) if c is not None else None
    def tables(self, sheet):
        s=self.sheet(sheet)
        if s is None:return []
        root,path,_=s
        rel_path=posixpath.join(posixpath.dirname(path),'_rels',posixpath.basename(path)+'.rels')
        rels=self._rels(rel_path);out=[]
        for n in root.xpath('.//x:tablePart',namespaces=N):
            target=rels.get(n.get(q('r','id')))
            if target:
                p=self.part(path,target)
                if p in self.names:out.append(xml(self.z,p))
        return out
    def text(self,cell):
        if cell is None:return None
        if cell.get('t')=='inlineStr':return ''.join(cell.xpath('.//x:is//x:t/text()',namespaces=N))
        if cell.get('t')=='s':
            idx=int(cell.findtext('x:v',default='0',namespaces=N))
            if 'xl/sharedStrings.xml' in self.names:
                root=xml(self.z,'xl/sharedStrings.xml')
                nodes=root.xpath('./x:si',namespaces=N)
                if idx<len(nodes):return ''.join(nodes[idx].xpath('.//x:t/text()',namespaces=N))
            return None
        return cell.findtext('x:v',default=None,namespaces=N)
    def named(self,name):
        return [n for n in self.wb.xpath('.//x:definedName',namespaces=N) if n.get('name','').casefold()==name.casefold()]

def excel_check(path,starter,rule):
    typ,*r=rule
    a=ExcelBook(path);b=ExcelBook(starter)
    try:
        if typ=='excel_col_width':
            sheet,first,last,width=r
            s=a.sheet(sheet)
            if s is None:return maybe('Không tìm thấy trang tính cần kiểm tra độ rộng.')
            cols=s[0].xpath('.//x:cols/x:col',namespaces=N)
            values=[]
            for i in range(first,last+1):
                matched=[el for el in cols if int(el.get('min','0'))<=i<=int(el.get('max','0')) and el.get('width')]
                values.append(float(matched[-1].get('width')) if matched else None)
            if any(v is None for v in values):return maybe('Tệp chưa có độ rộng riêng của một số cột; cần kiểm tra Excel.')
            return passfail(all(abs(v-width)<=0.06 for v in values),f'Cột {first}–{last} có độ rộng {values}; cần {width}',str(width),str(values))
        if typ=='excel_table_name':
            sheet,name=r
            tbl=a.tables(sheet)
            return passfail(any(t.get('displayName')==name for t in tbl),f'Tên bảng {name}: '+str([t.get('displayName') for t in tbl]),name,str([t.get('displayName') for t in tbl]))
        if typ=='excel_row_stripes':
            sheet=r[0]
            tbl=a.tables(sheet)
            if len(tbl)!=1:return maybe('Không xác định duy nhất một bảng để kiểm tra Banded Rows.')
            el=tbl[0].find('x:tableStyleInfo',namespaces=N)
            return passfail(el is not None and el.get('showRowStripes')=='1',f'Tô xen kẽ hàng trong bảng: {el.get("showRowStripes") if el is not None else "không có"}', 'showRowStripes=1',el.get('showRowStripes','') if el is not None else '')
        if typ=='excel_clear_cf':
            sheet=r[0]
            s=a.sheet(sheet);bs=b.sheet(sheet)
            if s is None or bs is None:return maybe('Thiếu trang tính.')
            current=s[0].xpath('.//x:conditionalFormatting',namespaces=N)
            old=bs[0].xpath('.//x:conditionalFormatting',namespaces=N)
            if len(r)==1:
                if not old:return maybe('Tệp gốc đã không có định dạng có điều kiện.')
                return passfail(len(current)==0,f'Số nhóm Conditional Formatting còn lại: {len(current)}','0',str(len(current)))
            target=r[1]
            # Verify target header column rather than clearing conditions on unrelated columns.
            headers=[]
            for row in bs[0].xpath('.//x:sheetData/x:row',namespaces=N):
                for cell in row.xpath('./x:c',namespaces=N):
                    if norm(b.text(cell)).casefold()==target.casefold():headers.append(re.match('[A-Z]+',cell.get('r')).group())
            if len(headers)!=1:return maybe('Không xác định được duy nhất cột đích của Conditional Formatting.')
            col=headers[0]
            def covers(n):
                return any(re.match(r'\$?([A-Z]+)',token).group(1)==col for token in n.get('sqref','').split() if re.match(r'\$?([A-Z]+)',token))
            if not any(covers(n) for n in old):return maybe('Không có quy tắc nguồn rõ ràng áp dụng vào cột đích.')
            return passfail(not any(covers(n) for n in current),f'Conditional Formatting của cột {col} đã được xóa', '0',str(sum(covers(n) for n in current)))
        if typ=='excel_freeze':
            sheet,num=r;s=a.sheet(sheet)
            if s is None:return maybe('Không tìm thấy trang tính.')
            ps=s[0].xpath('.//x:sheetViews/x:sheetView/x:pane',namespaces=N)
            if len(ps)!=1:return passfail(False,'Chưa cố định hàng.')
            el=ps[0];n=float(el.get('ySplit',0));st=el.get('state','')
            return passfail(n==num and st in ('frozen','frozenSplit'),f'Freeze Panes: ySplit={n}; state={st}; cần {num} hàng',str(num),str(n))
        if typ in ('excel_alignment','excel_wrap'):
            sheet,ref,*rr=r; refs=list(a.cells_in_range(sheet,ref));obs=[]
            for addr in refs:
                el=a.style(a.cell(sheet,addr))
                align=el.find('x:alignment',namespaces=N) if el is not None else None
                obs.append(align.get('horizontal') if typ=='excel_alignment' and align is not None else
                           align.get('wrapText') if typ=='excel_wrap' and align is not None else None)
            expected='left' if typ=='excel_alignment' else '1'
            if not refs:return maybe('Vùng ô không hợp lệ.')
            return passfail(all(v==expected for v in obs),f'Định dạng {ref}: {obs}; yêu cầu {expected}',expected,str(obs))
        if typ in ('excel_print_area','excel_print_titles'):
            sheet,ref=r;target='_xlnm.Print_Area' if typ=='excel_print_area' else '_xlnm.Print_Titles'
            sheetidx=next((i for i,s in enumerate(a.sheetdefs) if s.get('name','').casefold()==sheet.casefold()),None)
            if sheetidx is None:return maybe('Thiếu trang tính.')
            matches=[n for n in a.named(target) if int(n.get('localSheetId','-1'))==sheetidx]
            actual=norm(matches[0].text) if matches else ''
            ok=(sheet.casefold() in actual.casefold() and ref.replace('$','').upper() in actual.replace('$','').upper())
            return passfail(ok,f'Vùng in của {sheet}: {actual}; cần {ref}',ref,actual)
        if typ=='excel_named_range':
            name,sheet,ref=r
            matches=a.named(name);observed=[norm(n.text) for n in matches]
            ok=any(sheet.casefold() in v.casefold() and ref.replace('$','').upper() in v.replace('$','').upper() for v in observed)
            return passfail(ok,f'Vùng được đặt tên {name}: {observed}',f'{sheet}!{ref}',str(observed))
        if typ=='excel_hide_rows':
            sheet,rows=r;s=a.sheet(sheet)
            if s is None:return maybe('Thiếu trang tính.')
            obs=[]
            for i in rows:
                xs=s[0].xpath('.//x:sheetData/x:row[@r=$n]',namespaces=N,n=str(i))
                obs.append(bool(xs and xs[0].get('hidden')=='1'))
            return passfail(all(obs),f'Ẩn các hàng {rows}: {obs}',str(rows),str(obs))
        if typ=='excel_row_height':
            sheet,rows,expected=r;s=a.sheet(sheet)
            if s is None:return maybe('Thiếu trang tính.')
            if isinstance(rows,int):rows=[rows]
            vals=[]
            for num in rows:
                els=s[0].xpath('.//x:sheetData/x:row[@r=$n]',namespaces=N,n=str(num))
                vals.append(float(els[0].get('ht')) if els and els[0].get('ht') else None)
            return passfail(all(v is not None and abs(v-expected)<.03 for v in vals),f'Chiều cao hàng {rows}: {vals}; cần {expected}',str(expected),str(vals))
        if typ in ('excel_formula','excel_formula_header'):
            if typ=='excel_formula':sheet,cell,fn,terms=r
            else:
                sheet,header,fn,terms=r
                matches=[];s=a.sheet(sheet)
                if s is None:return maybe('Thiếu trang tính.')
                for c in s[0].xpath('.//x:sheetData/x:row/x:c',namespaces=N):
                    if norm(a.text(c)).casefold()==header.casefold():
                        col=re.match('[A-Z]+',c.get('r')).group();num=int(re.search('[0-9]+',c.get('r')).group());matches.append((col,num))
                if len(matches)!=1:return maybe('Không xác định duy nhất cột công thức theo tiêu đề.')
                col,num=matches[0];cell=f'{col}{num+1}'
            formula=(a.formula(sheet,cell) or '').upper().replace('$','')
            correct_fn=bool(re.search(r'(?:^|[+*\-(/])\s*(?:_XLFN\.)?'+fn.upper()+r'\s*\(',formula)) if fn else '*' in formula
            if fn=='SUM' and all(str(term).upper() in formula for term in terms):
                correct_fn=correct_fn or '+' in formula
            valid=correct_fn and all(str(term).upper() in formula for term in terms)
            # A matching function name alone is NOT proof that the right source
            # column was used.  Verify mandatory source references/structured names.
            sources={('New York City','D18'):[('D6','D7','D8')],
                     ('Food Inventory','G1'):[('C2','C3')],
                     ('Food Inventory','G2'):[('C2','C3')],
                     ('Report','B5'):[('A5','AGENT')],
                     ('Vacation','E26'):[('B26','PACKAGE CODE')],
                     ('Sales','C5'):[('B5','QUARTER 1')],
                     ('Qtr 2','F10'):[('E10','TOTAL')],
                     ('Fundraiser','C5'):[('A5','FIRSTNAME'),('B5','LASTNAME')],
                     ('Hours','H4'):[('J4',)],('Hours','I4'):[('A4',)],
                     ('Equipment','B4'):[('A4',)]}
            for choices in sources.get((sheet,cell),[]):
                if not any(token in formula for token in choices):valid=False
            if (sheet,cell) in (('Food Inventory','G1'),('Food Inventory','G2'),('New York City','D18')):
                # MAX/MIN/AVERAGE must refer to a range, not only constants.
                if ':' not in formula and '[' not in formula:valid=False
            return passfail(valid,f'Công thức {sheet}!{cell}: {formula or "(trống)"}; cần {fn} và {terms}',fn+'(...)',formula)
        if typ=='excel_remove_hyperlink':
            sheet,addr=r;s=a.sheet(sheet);bs=b.sheet(sheet)
            if s is None or bs is None:return maybe('Thiếu trang tính.')
            links=s[0].xpath('.//x:hyperlink[@ref=$n]',namespaces=N,n=addr)
            before=bs[0].xpath('.//x:hyperlink[@ref=$n]',namespaces=N,n=addr)
            if not before:return maybe('Ô nguồn không có hyperlink để xóa.')
            old=b.text(b.cell(sheet,addr));now=a.text(a.cell(sheet,addr))
            return passfail(not links and old==now,f'Hyperlink {sheet}!{addr} đã xóa; nội dung ô giữ nguyên.',old,now)
        if typ=='excel_clear_named':
            name=r[0];defs=b.named(name)
            if len(defs)!=1:return maybe('Vùng được đặt tên không duy nhất.')
            # Exact affected cell range can include multiple fragments; this parser handles the basic same-sheet range.
            text=norm(defs[0].text);m=re.fullmatch(r"'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)",text)
            if not m:return maybe('Vùng được đặt tên có công thức hoặc nhiều vùng, chưa hỗ trợ xác minh.')
            sheet,c1,r1,c2,r2=m.groups();ref=f'{c1}{r1}:{c2}{r2}'
            old=[b.cell(sheet,x) for x in b.cells_in_range(sheet,ref)]
            now=[a.cell(sheet,x) for x in a.cells_in_range(sheet,ref)]
            if not any(c is not None and (c.find('x:v',namespaces=N) is not None or c.find('x:is',namespaces=N) is not None or c.find('x:f',namespaces=N) is not None) for c in old):return maybe('Vùng nguồn đã trống.')
            bad=[c for c in now if c is not None and (c.find('x:v',namespaces=N) is not None or c.find('x:is',namespaces=N) is not None or c.find('x:f',namespaces=N) is not None)]
            return passfail(not bad,f'Đã xóa dữ liệu trong vùng {name}={text}, còn {len(bad)} ô có dữ liệu.', '0',str(len(bad)))
        if typ=='excel_table_to_range':
            sheet=r[0];old=b.tables(sheet);now=a.tables(sheet)
            if len(old)!=1:return maybe('Tệp gốc không có duy nhất một bảng.')
            if len(now)!=0:
                return passfail(False,f'Bảng {sheet} vẫn là Excel Table.', '0','1')
            # The instruction explicitly asks to retain cell formatting; do not PASS
            # if most source styles were cleared by a destructive conversion.
            source_ref=old[0].get('ref','')
            if not source_ref:return maybe('Không xác định được phạm vi bảng nguồn.')
            old_cells=[b.cell(sheet,ref) for ref in b.cells_in_range(sheet,source_ref)]
            new_cells=[a.cell(sheet,ref) for ref in a.cells_in_range(sheet,source_ref)]
            changed=sum(x is not None and y is not None and x.get('s','0')!=y.get('s','0') for x,y in zip(old_cells,new_cells))
            if changed>max(1,int(len(old_cells)*.10)):
                return review('Bảng đã chuyển vùng nhưng định dạng nhiều ô đã đổi; cần xem trực tiếp Excel.',
                              'The table became a range, but many cell styles changed; needs Excel review.',str(changed))
            return passfail(True,f'Đã chuyển bảng thành vùng thường; còn giữ định dạng ở các ô trong vùng {source_ref}.','0','0')
        if typ=='excel_rename_sheet':
            old,new=r;now={s.get('name') for s in a.sheetdefs};before={s.get('name') for s in b.sheetdefs}
            return passfail(new in now and old not in now and old in before,f'Đổi tên trang tính: {old} → {new}',new,str(now))
        if typ=='excel_page_view_break':
            sheet,row=r;s=a.sheet(sheet)
            if s is None:return maybe('Thiếu trang tính.')
            sv=s[0].xpath('.//x:sheetView',namespaces=N)
            br=s[0].xpath('.//x:rowBreaks/x:brk[@id=$id]',namespaces=N,id=str(row-1))
            return passfail(bool(sv and sv[0].get('view')=='pageLayout' and br),f'Page Layout và ngắt trang sau hàng {row-1}', 'pageLayout+break',str(bool(br)))
        if typ=='excel_split':
            sheet,num=r;s=a.sheet(sheet)
            if s is None:return maybe('Thiếu trang tính.')
            panes=s[0].xpath('.//x:sheetView/x:pane',namespaces=N)
            ok=bool(panes and panes[0].get('state','') not in ('frozen','frozenSplit') and float(panes[0].get('ySplit',0))>0)
            return passfail(ok,f'Split Panes theo chiều dọc: {panes[0].attrib if panes else "không có"}', 'split',str(ok))
        if typ=='excel_chart_sheet':
            name=r[0]
            sh=a.sheet(name)
            if sh is None:return passfail(False,f'Chưa có chart sheet mang tên {name}.')
            part=sh[1]
            if '/chartsheets/' not in part:return passfail(False,f'{name} không phải Chart Sheet.',name,part)
            old=b.sheet(name)
            return passfail(old is None,f'Đã tạo Chart Sheet mới: {name}',name,part)
        if typ=='excel_table_style':
            sheet,style,*rest=r;tables=a.tables(sheet)
            if len(tables)!=1:return maybe('Không xác định duy nhất bảng để kiểm tra style.')
            el=tables[0].find('x:tableStyleInfo',namespaces=N)
            actual=el.get('name','') if el is not None else ''
            banded=el.get('showRowStripes','') if el is not None else ''
            valid=actual.casefold()==style.casefold() and (not rest or not rest[0] or banded=='1')
            return passfail(valid,f'Table Style: {actual}; cần {style}; Banded Rows: {banded}',style,actual)
        if typ=='excel_new_table':
            sheet,ref,style=r;tbl=a.tables(sheet);old=b.tables(sheet)
            found=[t for t in tbl if t.get('ref','').upper()==ref.upper()]
            before=[t for t in old if t.get('ref','').upper()==ref.upper()]
            if not found:return passfail(False,f'Chưa tạo Excel Table trong vùng {ref}.',ref,'not found')
            styleinfo=found[0].find('x:tableStyleInfo',namespaces=N)
            currentstyle=styleinfo.get('name','') if styleinfo is not None else ''
            headers=int(found[0].get('headerRowCount','1'))==1
            return passfail(not before and currentstyle.casefold()==style.casefold() and headers,
                            f'Bảng mới {ref}; style {currentstyle}; có tiêu đề {headers}',style,currentstyle)
        if typ=='excel_filter_value':
            sheet,colname,value=r;tables=a.tables(sheet)
            if len(tables)!=1:return maybe('Không xác định duy nhất bảng để đọc bộ lọc.')
            tbl=tables[0];cols=tbl.xpath('./x:tableColumns/x:tableColumn',namespaces=N)
            indexes=[i for i,v in enumerate(cols) if norm(v.get('name')).casefold()==colname.casefold()]
            if len(indexes)!=1:return maybe('Không định danh được duy nhất cột lọc '+colname+'.')
            filters=tbl.xpath('./x:autoFilter/x:filterColumn[@colId=$n]//x:filter',namespaces=N,n=str(indexes[0]))
            vals=[n.get('val','') for n in filters]
            return passfail(vals==[value],f'Bộ lọc {sheet}.{colname}: {vals}; cần đúng {value}',value,str(vals))
        if typ=='excel_header_alignment':
            sheet,header,alignment,indent=r;sh=a.sheet(sheet)
            if sh is None:return maybe('Thiếu trang tính.')
            found=[]
            for el in sh[0].xpath('.//x:sheetData/x:row/x:c',namespaces=N):
                if norm(a.text(el)).casefold()==header.casefold():found.append(el.get('r'))
            if len(found)!=1:return maybe('Không xác định duy nhất cột '+header+'.')
            col=re.match('[A-Z]+',found[0]).group();row=int(re.search(r'[0-9]+',found[0]).group())+1
            cf=a.cell(sheet,f'{col}{row}');el=a.style(cf)
            aln=el.find('x:alignment',namespaces=N) if el is not None else None
            h=aln.get('horizontal','') if aln is not None else ''
            i=int(aln.get('indent','0')) if aln is not None else 0
            return passfail(h==alignment and i==indent,f'Alignment: {h}; Indent={i}; cần {alignment}/{indent}',alignment,str((h,i)))
        if typ=='excel_date_footer_normal':
            sheet=r[0];s=a.sheet(sheet)
            if s is None:return maybe('Thiếu trang tính.')
            footer=s[0].find('x:headerFooter/x:oddFooter',namespaces=N)
            text=footer.text if footer is not None else ''
            view=s[0].xpath('.//x:sheetViews/x:sheetView',namespaces=N)
            v=view[0].get('view','normal') if view else 'normal'
            return passfail('&L' in text and ('&D' in text or '&[Date]' in text) and v=='normal',
                            f'Footer={text}; View={v}; cần Left date / Normal', 'date|normal',str((text,v)))
        if typ=='excel_fit_one_page':
            sheet=r[0];s=a.sheet(sheet)
            if s is None:return maybe('Thiếu trang tính.')
            setup=s[0].find('x:pageSetup',namespaces=N)
            pr=s[0].find('x:sheetPr/x:pageSetUpPr',namespaces=N)
            actual=(setup.get('fitToWidth') if setup is not None else None,
                    setup.get('fitToHeight') if setup is not None else None,
                    pr.get('fitToPage') if pr is not None else None)
            return passfail(actual==('1','1','1'),f'Fit to one page: {actual}; cần (1,1,1)', '(1,1,1)',str(actual))
        if typ=='excel_table_total_row':
            sheet=r[0];tables=a.tables(sheet)
            if len(tables)!=1:return maybe('Không xác định duy nhất Excel Table.')
            tbl=tables[0];has=tbl.get('totalsRowCount','0')!='0' or tbl.get('totalsRowShown','0')=='1'
            functions=[c.get('totalsRowFunction','') for c in tbl.xpath('./x:tableColumns/x:tableColumn',namespaces=N)]
            return passfail(has and 'sum' in functions,f'Total Row: {has}; hàm: {functions}', 'sum',str(functions))
    finally:
        a.close();b.close()
    return maybe('Chưa có bộ kiểm tra xác thực cho thao tác Excel này.')

def slide_title(slide):
    if slide.shapes.title:return norm(slide.shapes.title.text)
    return ''
def pres_names(path):
    from pptx import Presentation
    return [slide_title(s) for s in Presentation(path).slides]
def pptx_check(path,starter,rule):
    from pptx import Presentation
    typ,*r=rule;a=Presentation(path);b=Presentation(starter)
    if typ=='ppt_chart_kind':
        num,kind=r
        if len(a.slides)<num:return maybe('Thiếu slide cần kiểm tra.')
        charts=[s.chart for s in a.slides[num-1].shapes if s.has_chart]
        if len(charts)!=1:return maybe('Không xác định duy nhất biểu đồ trên slide.')
        from pptx.enum.chart import XL_CHART_TYPE
        want=XL_CHART_TYPE.LINE_MARKERS if kind=='line' else None
        return passfail(want is not None and charts[0].chart_type==want,
                        f'Chart Type trên slide {num}: {charts[0].chart_type}; cần {want}',str(want),str(charts[0].chart_type))
    if typ=='ppt_table_change':
        num,delta_rows,delta_cols,new_header=r
        if len(a.slides)<num or len(b.slides)<num:return maybe('Thiếu slide cần kiểm tra.')
        tables=[s.table for s in a.slides[num-1].shapes if s.has_table]
        btables=[s.table for s in b.slides[num-1].shapes if s.has_table]
        if len(tables)!=1 or len(btables)!=1:return maybe('Không xác định duy nhất bảng tương ứng.')
        t=tables[0];bt=btables[0]
        headers=[c.text for c in t.rows[0].cells]
        ok=len(t.rows)==len(bt.rows)+delta_rows and len(t.columns)==len(bt.columns)+delta_cols and headers[-1]==new_header
        return passfail(ok,f'Bảng slide {num}: {len(t.rows)} hàng, {len(t.columns)} cột; tiêu đề cuối {headers[-1]!r}',new_header,str((len(t.rows),len(t.columns),headers[-1])))
    if typ=='ppt_show_type':
        name=r[0]
        with ZipFile(path) as z:
            root=xml(z,'ppt/presentation.xml')
            show=root.find('p:showPr',namespaces=N)
            if show is None:return passfail(False,'Chưa thiết lập kiểu trình chiếu.')
            browsing=show.find('p:browse',namespaces=N)
            ok=(name=='browsed' and browsing is not None and show.get('advanceMode','manual') in ('manual',''))
            return passfail(ok,f'Kiểu trình chiếu: {"Browsing" if browsing is not None else "khác"}',name,str(bool(browsing)))
    if typ=='ppt_text_columns':
        num,columns,inch=r
        if len(a.slides)<num:return maybe('Không có slide yêu cầu.')
        vals=[]
        for shape in a.slides[num-1].shapes:
            if not shape.has_text_frame:continue
            txt=norm(shape.text)
            if len(txt)<30:continue
            props=shape._element.xpath('.//*[local-name()="bodyPr"]')
            for prop in props:
                val=int(prop.get('numCol','1'))
                spc=float(prop.get('spcCol','0'))/914400
                vals.append((val,spc))
        if not vals:return maybe('Không tìm thấy khung nội dung chữ trên slide.')
        return passfail(any(c==columns and abs(spc-inch)<.06 for c,spc in vals),f'Cột nội dung slide {num}: {vals}; cần {columns} cột, cách {inch} inch',str((columns,inch)),str(vals))
    if typ=='ppt_handout_header':
        target=r[0]
        with ZipFile(path) as z:
            paths=[p for p in z.namelist() if re.fullmatch(r'ppt/handoutMasters/handoutMaster[0-9]+\.xml',p)]
            if not paths:return maybe('Tệp chưa có Handout Master để kiểm tra.')
            texts=[''.join(xml(z,p).xpath('.//a:t/text()',namespaces=N)) for p in paths]
            return passfail(any(target in txt for txt in texts),f'Handout Header cần có {target}: {texts}',target,str(texts))
    if typ=='ppt_export_file':
        return maybe('Không thể kiểm chứng bản PDF/XPS đã lưu chỉ từ tệp PPTX; giảng viên cần kiểm tra đường dẫn và thời điểm tạo file.')
    if typ=='ppt_move_title':
        title,index=r;matches=[i+1 for i,s in enumerate(a.slides) if slide_title(s)==title]
        if len(matches)!=1:return maybe('Tiêu đề slide không duy nhất, cần xác minh thủ công.')
        before=[i+1 for i,s in enumerate(b.slides) if slide_title(s)==title]
        return passfail(matches[0]==index and before!=matches,f'Slide {title}: vị trí {matches[0]}, yêu cầu {index}',str(index),str(matches[0]))
    if typ=='ppt_move_slide':
        src,target=r
        if len(a.slides)!=len(b.slides) or len(b.slides)<max(src,target):return maybe('Số slide nguồn và bài làm không tương ứng.')
        original=slide_title(b.slides[src-1]);current=slide_title(a.slides[target-1]);old=slide_title(b.slides[target-1])
        if not original or original==old:return maybe('Không định danh được duy nhất slide cần di chuyển.')
        return passfail(current==original,f'Slide ban đầu số {src} ("{original}") hiện ở vị trí {target}: {current}',original,current)
    if typ=='ppt_delete_title':
        title=r[0];old=pres_names(starter);current=pres_names(path)
        if title not in old:return maybe('Tệp gốc không có slide cần xóa.')
        return passfail(title not in current and len(current)==len(old)-1,f'Xóa slide {title}: còn {len(current)} slide','deleted',str(title in current))
    if typ=='ppt_title_at':
        num,title=r
        if len(a.slides)<num:return passfail(False,'Bài làm chưa có đủ slide.')
        return passfail(slide_title(a.slides[num-1])==title,f'Slide {num} cần tiêu đề {title}',title,slide_title(a.slides[num-1]))
    if typ=='ppt_size':
        width,height=r;obs=(a.slide_width/914400,a.slide_height/914400)
        return passfail(abs(obs[0]-width)<0.012 and abs(obs[1]-height)<0.012,f'Kích thước slide (inch): {obs}; cần {width}×{height}',str((width,height)),str(obs))
    if typ=='ppt_table_at':
        num,rows,cols,*extra=r
        if extra:
            name=extra[0];slides=[s for s in a.slides if slide_title(s)==name]
            if len(slides)!=1:return maybe('Không xác định duy nhất slide có tiêu đề yêu cầu.')
            selected=slides[0]
        else:
            if len(a.slides)<num:return maybe('Không có slide cần kiểm tra.')
            selected=a.slides[num-1]
        def counts(sl):return [(len(s.table.rows),len(s.table.columns)) for s in sl.shapes if s.has_table]
        obs=counts(selected)
        return passfail((rows,cols) in obs,f'Bảng trên slide: {obs}; yêu cầu {rows} hàng × {cols} cột',str((rows,cols)),str(obs))
    if typ=='ppt_unhide':
        title=r[0]
        candidates=[s for s in a.slides if slide_title(s)==title]
        if len(candidates)!=1:return maybe('Không xác định slide duy nhất theo tiêu đề.')
        root=candidates[0]._element
        return passfail(root.get('show') not in ('0','false'),f'Trạng thái hiển thị slide "{title}": {root.get("show", "default")}','visible',str(root.get('show')))
    if typ=='ppt_alt_title':
        num,title=r
        if len(a.slides)<num:return maybe('Không có slide mục tiêu.')
        vals=[]
        for s in a.slides[num-1].shapes:
            if s.has_table:
                for el in s._element.xpath('.//*[local-name()="cNvPr"]'):
                    vals.append(el.get('title',''))
        return passfail(title in vals,f'Alt Title của bảng: {vals}; cần {title}',title,str(vals))
    if typ=='ppt_section_name':
        target=r[0]
        with ZipFile(path) as z:
            root=xml(z,'ppt/presentation.xml')
            vals=[el.get('name','') for el in root.iter() if etree.QName(el).localname=='section']
        return passfail(target in vals,f'Tên phân vùng hiện tại: {vals}; cần {target}',target,str(vals))
    if typ=='ppt_chart_added':
        title,charttype=r
        candidates=[s for s in a.slides if slide_title(s)==title]
        if len(candidates)!=1:return maybe('Không xác định được slide mục tiêu.')
        from pptx.enum.chart import XL_CHART_TYPE
        old=[s for s in b.slides if slide_title(s)==title]
        new_charts=[s.chart.chart_type for s in candidates[0].shapes if s.has_chart]
        old_charts=[s.chart.chart_type for s in old[0].shapes if s.has_chart] if len(old)==1 else []
        want=XL_CHART_TYPE.PIE if charttype=='pie' else None
        return passfail(want is not None and new_charts.count(want)>old_charts.count(want),f'Biểu đồ {charttype} mới trên slide {title}: {new_charts}',str(want),str(new_charts))
    if typ=='ppt_custom_show':
        name,seq=r
        with ZipFile(path) as z:
            root=xml(z,'ppt/presentation.xml')
            shows=root.xpath('.//p:custShow[@name=$n]',namespaces=N,n=name)
            if len(shows)!=1:return passfail(False,f'Chưa tìm thấy Custom Show {name}.')
            slideids=shows[0].xpath('.//p:sld[@r:id]',namespaces=N)
            ids=[el.get(q('r','id')) for el in slideids]
            # Slide show entries reference relationship IDs from presentation.xml.rels,
            # which are the SAME IDs used by p:sldId in presentation.xml.
            presentation_ids=[el.get(q('r','id')) for el in root.xpath('.//p:sldIdLst/p:sldId',namespaces=N)]
            try:actual=[presentation_ids.index(rid)+1 for rid in ids]
            except ValueError:return maybe('Mã slide trong Custom Show không khớp danh sách slide.')
            return passfail(tuple(actual)==tuple(seq),f'Custom Show {name}: {actual}; cần {list(seq)}',str(list(seq)),str(actual))
    return maybe('Chưa có phép chấm Office xác thực cho Task này.')

def evaluate(path,starter,rule):
    typ=rule[0]
    if typ=='core_property':
        key,expected=rule[1:]
        actual=core_value(path,key)
        if actual is None:return maybe(f'Không đọc được thuộc tính {key}.')
        return passfail(norm(actual)==norm(expected),f'Thuộc tính {key}: {actual!r}; cần {expected!r}',expected,actual)
    suffix=Path(path).suffix.lower()
    if suffix=='.docx':return docx_check(path,starter,rule)
    if suffix=='.xlsx':return excel_check(path,starter,rule)
    if suffix=='.pptx':return pptx_check(path,starter,rule)
    return maybe('Định dạng Office chưa được hỗ trợ chấm máy.')
