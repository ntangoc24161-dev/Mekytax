import openpyxl, re, glob, os, hashlib, datetime as dt, shutil
from copy import copy
from collections import defaultdict

BASE = "G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/Dang kiem tra/KE HOACH/PHUC_NGUYEN_TIEN_3603698904"
TPL = "D:/SECOND BRAIN/javis-os/brains/Phân tích hồ sơ thuế/thu-muc-mau-ho-so-doanh-nghiep/MAU_FILE_TONG_HOP"
OUT = BASE + "/4. KET QUA PHAN TICH"
NORM_NAME = "Tong_hop_HDDT_BangKe_3603698904_2020-2025.xlsx"
NORM = BASE + "/ket-qua/cau-thanh/" + NORM_NAME
XMLD = BASE + "/1. DU LIEU THO NGANH THUE/1.1. To khai XML"
MST = "3603698904"
TEN = "CÔNG TY TNHH PHÚC NGUYÊN TIẾN"

CT_TPL = ['ct22','ct23','ct24','ct25','ct26','ct29','ct30','ct31','ct32','ct33',
          'ct34','ct35','ct36','ct37','ct38','ct39','ct40','ct41','ct42','ct43']


def pdate(v):
    if isinstance(v, dt.datetime):
        return v
    if v in (None, ''):
        return None
    s = str(v).strip()
    for f in ('%d/%m/%Y', '%Y-%m-%d', '%Y-%m-%d %H:%M:%S'):
        try:
            return dt.datetime.strptime(s[:19] if 'H' in f or ' ' in s else s, f)
        except ValueError:
            pass
    return None


def num(v):
    if v in (None, ''):
        return None
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


# ---------- 1. GTGT: 52 tờ khai 01/GTGT, gộp theo kỳ ----------
gtgt_files = sorted(glob.glob(XMLD + "/GTGT *.xml"))
allbytes = b''
recs = []
parse_err = 0
for f in gtgt_files:
    raw = open(f, 'rb').read()
    allbytes += raw
    t = raw.decode('utf-8', 'ignore')

    def g(k):
        m = re.search(r'<%s>\s*([^<]*?)\s*</%s>' % (k, k), t)
        return m.group(1).strip() if m else ''
    try:
        q, y = g('kyKKhai').split('/')
        rec = dict(year=int(y), q=int(q), loai=g('loaiTKhai'), ngay=pdate(g('ngayLapTKhai')),
                   file=os.path.basename(f))
        for c in CT_TPL:
            rec[c] = g(c)
        recs.append(rec)
    except ValueError:
        parse_err += 1
GTGT_HASH = hashlib.sha256(allbytes).hexdigest()

grp = defaultdict(list)
for r in recs:
    grp[(r['year'], r['q'])].append(r)
for k, lst in grp.items():
    lst.sort(key=lambda r: (r['loai'] == 'B', r['ngay'] or dt.datetime(1900, 1, 1)))
    bs = 0
    for r in lst:
        if r['loai'] == 'B':
            bs += 1
            r['lan'] = bs
        else:
            r['lan'] = 0
        r['hl'] = 'Có' if r is lst[-1] else 'Không'

in03_rows = []
for key in sorted(grp):
    for r in grp[key]:
        if r['hl'] != 'Có':
            pass
    for r in grp[key]:
        vals = [num(r[c]) for c in CT_TPL]
        in03_rows.append([r['year'], f"Q{r['q']}", 'Chính thức' if r['loai'] == 'C' else 'Bổ sung',
                          r['lan'], r['hl'], r['ngay']] + vals + [r['file']])

# ---------- 2. Bảng kê chuẩn hóa: HĐĐT + bảng kê ----------
wbn = openpyxl.load_workbook(NORM, read_only=True, data_only=True)
NORM_HASH = hashlib.sha256(open(NORM, 'rb').read()).hexdigest()


def body(name):
    return [r for r in wbn[name].iter_rows(values_only=True)][1:]


in01_rows = []
for sheet, chieu in [('HDDT_Mua_vao', 'MUA'), ('HDDT_Ban_ra', 'BAN')]:
    for r in body(sheet):
        if r[0] is None:
            continue
        d = pdate(r[3])
        partner_mst, partner_ten = r[5], r[6]
        if chieu == 'MUA':
            nb, ten_nb, nm, ten_nm = partner_mst, partner_ten, MST, TEN
        else:
            nb, ten_nb, nm, ten_nm = MST, TEN, partner_mst, partner_ten
        in01_rows.append([
            chieu, d.year if d else None, (d.month - 1) // 3 + 1 if d else None, d.month if d else None,
            r[1], r[2], d, nb, ten_nb, nm, ten_nm, partner_mst,
            None, None, None, None,
            num(r[7]), None, num(r[8]), num(r[9]), r[10], None, r[11], None,
            f"{r[1]}|{r[2]}|{partner_mst}",
            f"{NORM_NAME} / {sheet}",
        ])

in02_rows = []
for sheet, chieu in [('Bang_ke_Mua_vao', 'MUA'), ('Bang_ke_Ban_ra', 'BAN')]:
    for r in body(sheet):
        if r[0] is None:
            continue
        d = pdate(r[4])
        in02_rows.append([
            chieu, d.year if d else None, (d.month - 1) // 3 + 1 if d else None, d.month if d else None,
            None, r[3], d, r[5], r[6], r[7], r[8], None, None,
            num(r[9]), None, num(r[10]), num(r[11]), None, None, None, None, None,
            f"{r[3]}|{r[6]}",
            f"{NORM_NAME} / {sheet} / {r[12]}",
        ])


# ---------- 3. Ghi mẫu ----------
def write_rows(ws, rows):
    ncol = ws.max_column
    sty = [copy(ws.cell(3, c)._style) for c in range(1, ncol + 1)]
    for c in range(1, ncol + 1):
        ws.cell(3, c).value = None
    for i, row in enumerate(rows):
        assert len(row) == ncol, (ws.title, len(row), ncol)
        for c in range(1, ncol + 1):
            cell = ws.cell(3 + i, c)
            cell.value = row[c - 1]
            cell._style = copy(sty[c - 1])


def clear_example(ws):
    """Xóa dòng ví dụ VI_DU, giữ công thức có sẵn trong mẫu."""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(3, c).value
        if not (isinstance(v, str) and v.startswith('=')):
            ws.cell(3, c).value = None


def manifest(rows):
    return rows


# IN00 KQ1.1
man_kq11 = [
    ['N001', 'IN03_ToKhai_GTGT', 'XML tờ khai', 'XML', None, '2020', '2025', GTGT_HASH,
     'Có', 'Có', len(recs), parse_err, 'Đã nạp IN03',
     'Lấy 01/GTGT, mỗi kỳ 1 bản mới nhất (bản bổ sung ưu tiên). Hash = SHA-256 nối các XML GTGT.',
     '1. DU LIEU THO NGANH THUE/1.1. To khai XML/GTGT *.xml'],
    ['N002', 'IN01_HDDT', 'Bảng chuẩn hóa', 'XLSX', None, '2020', '2025', NORM_HASH,
     'Không', 'Có', len(body('HDDT_Mua_vao')) + len(body('HDDT_Ban_ra')), 0, 'Đã nạp IN01',
     'Lấy từ sheet HDDT_Mua_vao và HDDT_Ban_ra. Bên bán ra: đối tác nằm ở cột người mua.',
     'ket-qua/cau-thanh/' + NORM_NAME],
]
# IN00 KQ1.2
man_kq12 = [
    ['N001', 'IN02_BangKe', 'Bảng chuẩn hóa', 'XLSX', None, '2020', '2025', NORM_HASH,
     'Không', 'Có', len(body('Bang_ke_Mua_vao')) + len(body('Bang_ke_Ban_ra')), 0, 'Đã nạp IN02',
     'Lấy từ sheet Bang_ke_Mua_vao và Bang_ke_Ban_ra. Quý tính lại từ ngày HĐ.',
     'ket-qua/cau-thanh/' + NORM_NAME],
]


def build(template_name, out_name, plan):
    wb = openpyxl.load_workbook(TPL + "/" + template_name)
    for ws_name, rows in plan.items():
        ws = wb[ws_name]
        if rows is None:
            clear_example(ws)
        else:
            write_rows(ws, rows)
    dst = OUT + "/" + out_name
    wb.save(dst)
    return dst, {n: (len(p) if p is not None else 0) for n, p in plan.items()}


d1, c1 = build('KQ1.1_Kiem_ke_CQT.xlsx', 'KQ1.1_Kiem_ke_CQT_3603698904_2020-2025_v2.xlsx', {
    'IN00_Manifest': man_kq11,
    'IN01_HDDT': in01_rows,
    'IN03_ToKhai_GTGT': in03_rows,
    'IN04_BCTC_TNDN': None,
    'IN05_NLD_TNCN': None,
    'IN14_TMS_Nghia_vu': None,
})
d2, c2 = build('KQ1.2_Kiem_ke_ho_so_NNT.xlsx', 'KQ1.2_Kiem_ke_ho_so_NNT_3603698904_2020-2025_v2.xlsx', {
    'IN00_Manifest': man_kq12,
    'IN02_BangKe': in02_rows,
    'IN08_So_KeToan': None,
    'IN09_Kho_GiaThanh': None,
    'IN10_Chi_tien_mat': None,
    'IN11_Sao_ke_NH': None,
    'IN12_GDLK': None,
    'IN13_So_511_632': None,
})
print('KQ1.1', d1, c1)
print('KQ1.2', d2, c2)
print('GTGT tờ khai:', len(recs), 'kỳ:', len(grp), 'lỗi parse:', parse_err)
print('IN01 rows:', len(in01_rows), 'IN02 rows:', len(in02_rows))
