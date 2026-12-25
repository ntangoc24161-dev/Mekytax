# -*- coding: utf-8 -*-
"""Dựng bộ phát hành đồng loạt + thông báo mời giải trình TT03/TT06 từ PHOI_GOC.

Chỉ đọc PHOI_GOC và danh sách gốc. Mỗi (trạng thái, lần mời) ra 1 thư mục TT0x/Lan_n:
tờ trình, công văn, danh sách Word, Excel nguồn trộn thư, file Word trộn thư, README.
Cần Windows có Word + Excel, gói: openpyxl, lxml, pywin32.
"""
import argparse, copy, datetime, glob, io, os, re, sys, zipfile
from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', line_buffering=True)

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
XS = '{http://www.w3.org/XML/1998/namespace}space'
NNT = 'Phát hành thông báo giải trình, bổ sung thông tin, tài liệu'
PHOI_TTR = 'PHOI_To_trinh_phat_hanh_TB_giai_trinh.docx'
PHOI_CV = 'PHOI_Cong_van_phat_hanh_dong_loat.docx'
PHOI_DS = 'PHOI_Danh_sach_phat_hanh_dong_loat.docx'
PHOI_TB = 'PHOI_MailMerge_TB_Moi_GiaiTrinh_TT{}.docx'
# cột người dùng điền tay: dựng lại thì giữ giá trị cũ nếu danh sách gốc để trống
COT_TAY = ('So_TB', 'Thoi_gian_lam_viec', 'Ten_CCV', 'SDT_CCV', 'Thoi_ky_kiem_tra')
F_SO = '=IF(Nhap_chung!$B$1="",REPT(CHAR(160),10),Nhap_chung!$B$1&"")'
F_NGAY = ('=IF(Nhap_chung!$B$2="",REPT(CHAR(160),12),IF(ISNUMBER(Nhap_chung!$B$2),'
          'TEXT(Nhap_chung!$B$2,"dd/mm/yyyy"),Nhap_chung!$B$2&""))')


# ---------- docx/XML ----------
def load(p):
    with zipfile.ZipFile(p) as z:
        return {i.filename: z.read(i.filename) for i in z.infolist()}


def save(p, parts):
    b = io.BytesIO()
    with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as o:
        for n, x in parts.items():
            o.writestr(n, x)
    with open(p, 'wb') as f:
        f.write(b.getvalue())


def ser(r):
    return etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)


def ptext(p):
    return ''.join(t.text or '' for t in p.iter(W + 't'))


def mk(tag, **a):
    e = etree.Element(W + tag)
    for k, v in a.items():
        e.set(W + k, v)
    return e


ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline',
         'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
         'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText',
         'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath']


def rprset(r, tag, val=None):
    rp = r.find(W + 'rPr')
    if rp is None:
        rp = mk('rPr')
        r.insert(0, rp)
    for e in rp.findall(W + tag):
        rp.remove(e)
    e = mk(tag) if val is None else mk(tag, val=val)
    k, pos = ORDER.index(tag), len(rp)
    for j, c in enumerate(rp):
        n = c.tag.split('}')[1]
        if n in ORDER and ORDER.index(n) > k:
            pos = j
            break
    rp.insert(pos, e)


def style(p, bold=None):
    for r in p.iter(W + 'r'):
        rprset(r, 'i', '0'); rprset(r, 'iCs', '0'); rprset(r, 'caps', '0')
        if bold:
            rprset(r, 'b'); rprset(r, 'bCs')


def setrun(r, text):
    for t in r.findall(W + 't'):
        r.remove(t)
    t = mk('t'); t.text = text; t.set(XS, 'preserve'); r.append(t)


def settext(p, text):
    runs = [r for r in p.iter(W + 'r') if r.find(W + 't') is not None]
    keep = runs[0]
    for c in list(keep):
        if c.tag != W + 'rPr':
            keep.remove(c)
    setrun(keep, text)
    for r in p.iter(W + 'r'):
        if r is not keep:
            for c in r.findall(W + 't'):
                r.remove(c)


def thay(p, mau, moi, den=False):
    """Thay đoạn khớp regex (khớp đúng 1 lần), giữ định dạng run đầu; den=True thì tô đen."""
    runs = [r for r in p.iter(W + 'r') if r.find(W + 't') is not None]
    texts = [''.join(t.text or '' for t in r.findall(W + 't')) for r in runs]
    found = list(re.finditer(mau, ''.join(texts)))
    if len(found) != 1:
        sys.exit(f'PHOI đã đổi nội dung: mẫu {mau!r} khớp {len(found)} lần trong đoạn "{ptext(p)}"')
    a, b = found[0].span()
    pos, dau = 0, True
    for r, s in zip(runs, texts):
        x, y = pos, pos + len(s)
        pos = y
        if y <= a or x >= b:
            continue
        setrun(r, s[:max(a - x, 0)] + (moi if dau else '') + s[max(b - x, 0):])
        if dau and den:
            rprset(r, 'color', '000000')
        dau = False


def find(body, start, moi_noi=False):
    ps = body.iter(W + 'p') if moi_noi else body.findall(W + 'p')
    l = [p for p in ps if ptext(p).strip().startswith(start)]
    if len(l) != 1:
        sys.exit(f'PHOI đã đổi nội dung: cần đúng 1 đoạn bắt đầu bằng "{start}", thấy {len(l)}')
    return l[0]


def filltable(body, rows):
    tbls = [t for t in body.findall(W + 'tbl') if ptext(t.find(W + 'tr')).replace(' ', '').startswith('STTMST')]
    assert len(tbls) == 1, 'không tìm được bảng STT/MST trong phôi'
    tb = tbls[0]
    trs = tb.findall(W + 'tr')
    assert len(trs) == 2, 'bảng phôi phải có đúng 1 dòng tiêu đề + 1 dòng mẫu'
    head, proto = trs
    trpr = head.find(W + 'trPr')
    if trpr is None:
        trpr = mk('trPr')
        head.insert(1 if head[0].tag == W + 'tblPrEx' else 0, trpr)
    if trpr.find(W + 'tblHeader') is None:
        trpr.append(mk('tblHeader'))
    tb.remove(proto)
    for row in rows:
        tr = copy.deepcopy(proto)
        cells = tr.findall(W + 'tc')
        assert len(cells) == 3
        for tc, v in zip(cells, row):
            ps = tc.findall(W + 'p')
            for extra in ps[1:]:
                tc.remove(extra)
            settext(ps[0], str(v))
        tb.append(tr)


def mo(phoi):
    parts = load(phoi)
    root = etree.fromstring(parts['word/document.xml'])
    return parts, root, root.find(W + 'body')


def ghi(out, parts, root):
    parts['word/document.xml'] = ser(root)
    save(out, parts)


# ---------- tờ trình, công văn, danh sách ----------
def to_trinh(phoi, out, tt, lan, rows):
    parts, root, body = mo(phoi)
    ve, nd, dx = find(body, 'Về việc'), find(body, '- Nội dung công việc'), find(body, '- Đề xuất của cán bộ')
    settext(ve, f'Về việc: {NNT} (lần\u00a0{lan})'); style(ve, bold=True)
    settext(nd, f'- Nội dung công việc: Giải trình, bổ sung thông tin, tài liệu đối với {len(rows)} NNT '
                f'thuộc trạng thái {tt}, lần mời {lan} (danh sách kèm theo):')
    settext(dx, '- Đề xuất của cán bộ giải quyết: Kính đề nghị Ban Lãnh đạo Thuế cơ sở ban hành thông báo '
                'giải trình, bổ sung thông tin, tài liệu đối với các người nộp thuế có tên trong danh sách kèm theo.')
    for r in find(body, '+ Căn cứ Quyết định').iter(W + 'r'):
        rprset(r, 'color', '000000')
    filltable(body, rows)
    style(nd); style(dx)
    ghi(out, parts, root)


def cong_van(phoi, out, lan, n, ngay):
    parts, root, body = mo(phoi)
    ve = find(body, 'V/v', True)
    than = find(body, 'Ngày', True)
    sl = find(body, 'Số lượng', True)
    thay(ve, r'\(lần\s*\d+\)', f'(lần {lan})')
    thay(than, r'^\s*Ngày\s+.*?năm[\s\d]*,\s*', f'Ngày {ngay:%d} tháng {ngay:%m} năm {ngay.year}, ', den=True)
    thay(than, r'\(lần\s*\d+\)', f'(lần {lan})')
    thay(sl, r'^.*$', f'Số lượng {n} thông báo (có danh sách đính kèm).', den=True)
    ghi(out, parts, root)


def danh_sach(phoi, out, lan, rows):
    parts, root, body = mo(phoi)
    title = find(body, 'DANH SÁCH')
    assert ptext(title).strip() == 'DANH SÁCH', 'phôi danh sách: tiêu đề phải là "DANH SÁCH"'
    sub = title.getnext()
    settext(sub, f'{NNT.replace("Phát hành ", "Phát hành đồng loạt ")} (lần {lan})'); style(sub, bold=True)
    filltable(body, rows)
    ghi(out, parts, root)


# ---------- thông báo trộn thư ----------
def run_with(rpr, *children):
    r = mk('r')
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    r.extend(children)
    return r


def text_el(s):
    t = mk('t'); t.text = s; t.set(XS, 'preserve')
    return t


def field(rpr, name):
    it = mk('instrText'); it.text = f' MERGEFIELD {name} '; it.set(XS, 'preserve')
    return [run_with(rpr, mk('fldChar', fldCharType='begin')), run_with(rpr, it),
            run_with(rpr, mk('fldChar', fldCharType='separate')),
            run_with(rpr, text_el(f'«{name}»')), run_with(rpr, mk('fldChar', fldCharType='end'))]


def fieldize(root):
    """Đổi chữ «Ten_cot» gõ tay trong phôi thành trường MERGEFIELD thật."""
    for r in list(root.iter(W + 'r')):
        kids = [c for c in r if c.tag != W + 'rPr']
        if len(kids) > 1:
            rpr = r.find(W + 'rPr')
            for c in kids:
                r.addprevious(run_with(rpr, c))
            r.getparent().remove(r)
    for p in root.iter(W + 'p'):
        while True:
            txt, spans = '', []
            for r in p.iter(W + 'r'):
                t = r.find(W + 't')
                s = (t.text or '') if t is not None else ('\x00' if any(c.tag != W + 'rPr' for c in r) else '')
                spans.append((len(txt), len(txt) + len(s), r))
                txt += s
            m = None
            for cand in re.finditer('«([^«»\x00]+)»', txt):
                first = next(r for a, b, r in spans if a <= cand.start() < b)
                prev = first.getprevious()
                fc = prev.find(W + 'fldChar') if prev is not None else None
                if not (fc is not None and fc.get(W + 'fldCharType') == 'separate'):
                    m = cand
                    break
            if m is None:
                break
            hit = [(a, b, r) for a, b, r in spans if a < m.end() and b > m.start()]
            a0, _, r0 = hit[0]
            _, b1, r1 = hit[-1]
            before, after = txt[a0:m.start()], txt[m.end():b1]
            rpr = r0.find(W + 'rPr')
            new = ([run_with(rpr, text_el(before))] if before else []) + field(rpr, m.group(1)) + \
                  ([run_with(r1.find(W + 'rPr'), text_el(after))] if after else [])
            for e in new:
                r0.addprevious(e)
            for _, _, r in hit:
                r.getparent().remove(r)


def thong_bao(phoi, out):
    parts = load(phoi)
    xml = parts['word/document.xml'].decode('utf-8')
    xml = xml.replace('MERGEFIELD Thời_kỳ_kiểm_tra ', 'MERGEFIELD Thoi_ky_kiem_tra ')
    root = etree.fromstring(xml.encode('utf-8'))
    for it in list(root.iter(W + 'instrText')):
        if 'Thoi_ky_kiem_tra' in it.text:
            r = it.getparent()
            end = r.getnext()
            fc = end.find(W + 'fldChar')
            if fc is not None and fc.get(W + 'fldCharType') == 'end':
                end.addprevious(run_with(r.find(W + 'rPr'), mk('fldChar', fldCharType='separate')))
                end.addprevious(run_with(r.find(W + 'rPr'), text_el('«Thoi_ky_kiem_tra»')))
    fieldize(root)
    parts['word/document.xml'] = ser(root)
    # bỏ nguồn trộn thư cũ gắn trong phôi
    s = etree.fromstring(parts['word/settings.xml'])
    for e in s.findall(W + 'mailMerge'):
        s.remove(e)
    parts['word/settings.xml'] = ser(s)
    rel = 'word/_rels/settings.xml.rels'
    if rel in parts:
        rr = etree.fromstring(parts[rel])
        for e in list(rr):
            if 'mailMerge' in e.get('Type'):
                rr.remove(e)
        parts[rel] = ser(rr)
    save(out, parts)
    names = set()
    for it in root.iter(W + 'instrText'):
        m = re.search(r'MERGEFIELD\s+"?([^\s"\\]+)', it.text or '')
        if m:
            names.add(m.group(1))
    return names


# ---------- Excel nguồn ----------
def doc_cu(files):
    """Giá trị người dùng đã điền trong bộ cũ: theo MST và ô Nhap_chung theo nhóm."""
    tay, chung = {}, {}
    for key, f in files.items():
        wb = load_workbook(f, data_only=True)
        ws = wb.worksheets[0]
        h = [c.value for c in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            d = dict(zip(h, row))
            tay[str(d.get('MST'))] = {c: d.get(c) for c in COT_TAY if d.get(c) not in (None, '')}
        if 'Nhap_chung' in wb.sheetnames:
            n = wb['Nhap_chung']
            chung[key] = (n['B1'].value, n['B2'].value)
    return tay, chung


def ghi_excel(path, sheet, header, rows, b1, b2):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(header)
    for d in rows:
        ws.append([d.get(c) for c in header])
    for row in ws.iter_rows(min_row=1):
        for name, c in zip(header, row):
            if isinstance(c.value, str) and c.value.startswith('=') and name not in ('So_dong_loat', 'Ngay_dong_loat'):
                c.data_type = 's'
            if name in ('MST', 'CCCD', 'SDT', 'SDT_CCV'):
                c.number_format = '@'
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = 'A2'
    n = wb.create_sheet('Nhap_chung')
    n['A1'] = 'Số văn bản phát hành đồng loạt (chỉ ghi số)'
    n['A2'] = 'Ngày văn bản phát hành đồng loạt (ngày/tháng/năm)'
    n['A4'] = 'Điền 2 ô màu vàng, bấm Lưu, đóng file rồi mới mở file Word trộn thư.'
    n.column_dimensions['A'].width = 52
    n.column_dimensions['B'].width = 22
    n['B1'], n['B2'] = b1, b2
    n['B1'].number_format = '@'
    n['B2'].number_format = 'dd/mm/yyyy'
    for o in ('B1', 'B2'):
        n[o].fill = PatternFill('solid', 'FFFF00')
    n.sheet_properties.tabColor = 'FFFF00'
    wb.save(path)


# ---------- Word/Excel COM ----------
def norm(s):
    return re.sub(r'[\s\xa0]+', ' ', str(s)).strip()


def co_gon_tt03(doc):
    """Thu nhỏ cỡ chữ các dòng trống của thông báo TT03 để tên/địa chỉ dài vẫn vừa 1 trang.
    Chỉ gọi khi bản trộn tràn trang; không đổi chữ, khoảng ký vẫn còn ~5 dòng."""
    ps = [p.Range for p in doc.Paragraphs]
    tx = [r.Text.replace('\r', '').replace('\x07', '').strip() for r in ps]
    try:
        i_tb = next(i for i, t in enumerate(tx) if t == 'THÔNG BÁO')
        i_vv = next(i for i, t in enumerate(tx) if t.startswith('Về việc'))
        i_pho = next(i for i, t in enumerate(tx) if t.startswith('PHÓ TRƯỞNG'))
        i_ten = next(i for i, t in enumerate(tx) if t.startswith('Nguyễn Thị Lệ An'))
    except StopIteration:
        return False
    for i in range(i_tb - 1, 0, -1):  # các ô trống ngay trên chữ THÔNG BÁO
        if tx[i] == '':
            ps[i].Font.Size = 8
        else:
            break
    if tx[i_vv + 1] == '':
        ps[i_vv + 1].Font.Size = 6
    for i in range(i_pho + 1, i_ten):  # khoảng ký: giữ 5 dòng, hạ cỡ chữ
        if tx[i] == '':
            ps[i].Font.Size = 11
    ps[-1].Font.Size = 1
    return True


def tron_va_kiem(word, tb, xl, sheet, rows, tt):
    pages, loi, gon = _tron_va_kiem(word, tb, xl, sheet, rows, tt, False)
    if tt == '03' and pages != len(rows):
        pages, loi, gon = _tron_va_kiem(word, tb, xl, sheet, rows, tt, True)
        if not any('trang, chuẩn' in x for x in loi):
            print('  TT03: đã thu nhỏ các dòng trống của phôi để vừa 1 trang mỗi bản')
    return pages, loi


def _tron_va_kiem(word, tb, xl, sheet, rows, tt, gon):
    doc = word.Documents.Open(tb)
    res = None
    try:
        if gon:
            co_gon_tt03(doc)
        mm = doc.MailMerge
        mm.MainDocumentType = 0
        if mm.State != 2:  # chưa gắn nguồn dữ liệu
            mm.OpenDataSource(Name=xl, ReadOnly=True, LinkToSource=True, AddToRecentFiles=False,
                              SQLStatement=f'SELECT * FROM `{sheet}$`')
        doc.Save()
        mm.Destination = 0
        mm.Execute(False)
        res = word.ActiveDocument
        secs = [norm(res.Sections(i).Range.Text) for i in range(1, res.Sections.Count + 1)]
        secs = [s for s in secs if s]
        pages = res.ComputeStatistics(2)
    finally:
        if res is not None:
            res.Close(False)
        doc.Close(False)
    loi = []
    if len(secs) != len(rows):
        loi.append(f'trộn ra {len(secs)} thông báo, danh sách có {len(rows)}')
    cot = ['MST', 'Ten_NNT', 'Dia_chi', 'NDD'] + (['CCCD'] if tt == '06' else [])
    for k, (d, s) in enumerate(zip(rows, secs), 1):
        for c in cot:
            if d.get(c) not in (None, '') and norm(d[c]) not in s:
                loi.append(f'bản {k}: thiếu {c} = {d[c]}')
        if '«' in s:
            loi.append(f'bản {k}: còn trường chưa trộn')
        if 'phát hành đồng loạt' not in s:
            loi.append(f'bản {k}: thiếu dòng văn bản phát hành đồng loạt')
    chuan = len(rows) * (2 if tt == '06' else 1)
    if pages != chuan:
        loi.append(f'{pages} trang, chuẩn {chuan} (TT03 1 trang, TT06 2 trang mỗi bản)')
    return pages, loi, gon


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--moi', required=True, help='thư mục MOI DONG LOAT (chứa PHOI_GOC)')
    ap.add_argument('--danh-sach', required=True, help='Excel gốc có sheet Phan1_Con_moi')
    ap.add_argument('--ngay', required=True, help='ngày ban hành thông báo mời, dd/mm/yyyy (do người dùng chỉ định)')
    ap.add_argument('--ra', help='thư mục xuất, mặc định <moi>/Bo_phat_hanh')
    ap.add_argument('--ghi-de', action='store_true', help='cho phép ghi đè bộ đã có')
    a = ap.parse_args()
    ngay = datetime.datetime.strptime(a.ngay, '%d/%m/%Y')
    moi = os.path.abspath(a.moi)
    phoi = os.path.join(moi, 'PHOI_GOC')
    ra = os.path.abspath(a.ra or os.path.join(moi, 'Bo_phat_hanh'))
    for f in (PHOI_TTR, PHOI_CV, PHOI_DS, PHOI_TB.format('03'), PHOI_TB.format('06')):
        if not os.path.exists(os.path.join(phoi, f)):
            sys.exit('thiếu phôi: ' + os.path.join(phoi, f))

    ws = load_workbook(a.danh_sach, data_only=True)['Phan1_Con_moi']
    header = [c.value for c in ws[1]]
    nhom, seen = {}, set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        d = dict(zip(header, row))
        if not d.get('MST'):
            continue
        d['MST'] = str(d['MST']).strip()
        m = re.fullmatch(r'TT(03|06)', str(d.get('Mau_TB')).strip())
        if not m or d.get('Lan_moi') in (None, ''):
            sys.exit(f"dòng MST {d['MST']}: Mau_TB/Lan_moi không hợp lệ")
        if d['MST'] in seen:
            sys.exit('MST trùng trong danh sách: ' + d['MST'])
        seen.add(d['MST'])
        nhom.setdefault((m.group(1), int(d['Lan_moi'])), []).append(d)
    if not nhom:
        sys.exit('danh sách trống')

    # kiểm trước toàn bộ, chưa ghi gì
    cu_ds, co_san = {}, []
    mau_file = ('1_To_trinh_*.docx', '2_Cong_van_*.docx', '3_Danh_sach_*.docx',
                '4_DS_MailMerge_*.xlsx', '4_TB_MailMerge_*.docx')
    for p in glob.glob(os.path.join(glob.escape(ra), 'TT0*', 'Lan_*')):
        key = (p.split(os.sep)[-2][2:], int(p.split('_')[-1]))
        fs = [f for m in mau_file for f in glob.glob(os.path.join(glob.escape(p), m))]
        if key not in nhom:
            if fs:
                print(f'CHÚ Ý: {p} có file nhưng danh sách không còn nhóm này, script không đụng tới')
            continue
        co_san += fs
        for f in fs:
            if os.path.basename(f).startswith('4_DS_'):
                cu_ds[key] = f
    if co_san and not a.ghi_de:
        sys.exit(f'đã có {len(co_san)} file trong {ra}. Thêm --ghi-de nếu người dùng đồng ý ghi đè.')
    khoa = []
    for f in co_san:
        try:
            open(f, 'r+b').close()
        except PermissionError:
            khoa.append(f)
    if khoa:
        sys.exit('đang mở, hãy đóng rồi chạy lại:\n' + '\n'.join(khoa))
    tay, chung = doc_cu(cu_ds)

    import win32com.client as wc
    xlapp = wc.DispatchEx('Excel.Application')
    word = None
    tong_loi, index = 0, []
    try:
        xlapp.Visible = False
        xlapp.DisplayAlerts = False
        word = wc.DispatchEx('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0
        for (tt, lan) in sorted(nhom, key=lambda k: (k[0] != '06', k[1])):
            ds = nhom[(tt, lan)]
            n = len(ds)
            d_out = os.path.join(ra, f'TT{tt}', f'Lan_{lan}')
            os.makedirs(d_out, exist_ok=True)
            duoi = f'TT{tt}_Lan{lan}_{n}'
            ten = [f'1_To_trinh_ban_hanh_TB_giai_trinh_{duoi}_DN.docx',
                   f'2_Cong_van_phat_hanh_dong_loat_{duoi}_TB.docx',
                   f'3_Danh_sach_phat_hanh_dong_loat_{duoi}_DN.docx',
                   f'4_DS_MailMerge_{duoi}_DN.xlsx',
                   f'4_TB_MailMerge_{duoi}_DN.docx']
            t1, t2, t3, xl, tb = [os.path.join(d_out, x) for x in ten]
            bang = [(i, d['MST'], d.get('Ten_NNT') or '') for i, d in enumerate(ds, 1)]
            to_trinh(os.path.join(phoi, PHOI_TTR), t1, tt, lan, bang)
            cong_van(os.path.join(phoi, PHOI_CV), t2, lan, n, ngay)
            danh_sach(os.path.join(phoi, PHOI_DS), t3, lan, bang)

            cot = list(header) + (['Thoi_ky_kiem_tra'] if tt == '03' and 'Thoi_ky_kiem_tra' not in header else [])
            for d in ds:
                d.update(Ngay=ngay.day, Thang=ngay.month, Nam=ngay.year, So_dong_loat=F_SO, Ngay_dong_loat=F_NGAY)
                for c, v in tay.get(d['MST'], {}).items():
                    if d.get(c) in (None, ''):
                        d[c] = v
            fields = thong_bao(os.path.join(phoi, PHOI_TB.format(tt)), tb)
            thieu = sorted(fields - set(cot))
            if thieu:
                sys.exit(f'phôi TT{tt} có trường không có cột trong danh sách: {thieu}')
            sheet = f'Merge_TT{tt}_Lan{lan}'
            ghi_excel(xl, sheet, cot, ds, *chung.get((tt, lan), (None, None)))
            wb = xlapp.Workbooks.Open(xl)  # Excel tính công thức để Word đọc được
            xlapp.CalculateFull()
            wb.Save()
            wb.Close()
            pages, loi = tron_va_kiem(word, tb, xl, sheet, ds, tt)

            with open(os.path.join(d_out, 'README.txt'), 'w', encoding='utf-8') as f:
                f.write('\n'.join([
                    f'Bộ phát hành đồng loạt - trạng thái {tt} - lần mời {lan}: {n} NNT',
                    f'Ngày ban hành thông báo mời: {ngay:%d/%m/%Y}', *('- ' + x for x in ten),
                    'Số và ngày văn bản phát hành đồng loạt: mở 4_DS_MailMerge, sheet Nhap_chung, điền ô B1 (số) '
                    'và B2 (ngày), lưu, đóng rồi mở file trộn thư.']) + '\n')
            # số lượng đổi thì tên file đổi: xóa bản tên cũ, không để hai bản
            if a.ghi_de:
                for m in mau_file:
                    for f in glob.glob(os.path.join(glob.escape(d_out), m)):
                        if os.path.basename(f) not in ten:
                            os.remove(f)
                            print('  xóa bản tên cũ:', os.path.basename(f))
            index.append(f'- TT{tt} / lần {lan}: {n} NNT')
            tong_loi += len(loi)
            print(f'TT{tt} lần {lan}: {n} NNT, trộn {pages} trang, lỗi {len(loi)}')
            for x in loi[:10]:
                print('   ', x)
    finally:
        if word is not None:
            word.Quit(False)
        xlapp.Quit()
    tong = sum(len(v) for v in nhom.values())
    with open(os.path.join(ra, 'INDEX.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(['Bộ phát hành đồng loạt', *index, f'Tổng: {tong} NNT']) + '\n')
    print(f'Tổng {tong} NNT, {tong_loi} lỗi, thư mục: {ra}')
    sys.exit(1 if tong_loi else 0)


if __name__ == '__main__':
    main()
