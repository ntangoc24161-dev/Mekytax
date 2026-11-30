import openpyxl, re, datetime as dt
from copy import copy
from collections import defaultdict

BASE = "G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/Dang kiem tra/KE HOACH/PHUC_NGUYEN_TIEN_3603698904"
TPL = "D:/SECOND BRAIN/javis-os/brains/Phân tích hồ sơ thuế/thu-muc-mau-ho-so-doanh-nghiep/MAU_FILE_TONG_HOP"
OUT = BASE + "/4. KET QUA PHAN TICH"
NORM = BASE + "/ket-qua/cau-thanh/Tong_hop_HDDT_BangKe_3603698904_2020-2025.xlsx"
MST = "3603698904"
TEN = "CÔNG TY TNHH PHÚC NGUYÊN TIẾN"
LOADED = {'IN01', 'IN02', 'IN03'}           # đã nạp trong bản v2 này
EXPECT = [(y, q) for y in range(2020, 2026) for q in range(1, 5)]  # 24 kỳ quý 2020-2025

# ---------- Phủ kỳ IN01, IN02, IN03 ----------
wbn = openpyxl.load_workbook(NORM, read_only=True, data_only=True)


def pdate(v):
    if isinstance(v, dt.datetime):
        return v
    return None


def quarters(sheet, col):
    s = set()
    n = 0
    bad = 0
    for r in list(wbn[sheet].iter_rows(values_only=True))[1:]:
        if r[0] is None:
            continue
        n += 1
        d = pdate(r[col])
        if d is None:
            bad += 1
            continue
        s.add((d.year, (d.month - 1) // 3 + 1))
    return s, n, bad


hd_m, n_hdm, bad_hdm = quarters('HDDT_Mua_vao', 3)
hd_b, n_hdb, bad_hdb = quarters('HDDT_Ban_ra', 3)
bk_m, n_bkm, bad_bkm = quarters('Bang_ke_Mua_vao', 4)
bk_b, n_bkb, bad_bkb = quarters('Bang_ke_Ban_ra', 4)
hd_q = hd_m | hd_b
bk_q = bk_m | bk_b
gtgt_q = {(2020, 1), (2020, 2), (2020, 3), (2020, 4), (2021, 1), (2021, 2), (2021, 3), (2021, 4),
          (2022, 1), (2022, 2), (2022, 3), (2022, 4), (2023, 1), (2023, 2), (2023, 3), (2023, 4),
          (2024, 1), (2024, 2), (2024, 3), (2024, 4), (2025, 1), (2025, 2), (2025, 3)}


def missing(qs):
    miss = [f"Q{q}/{y}" for (y, q) in EXPECT if (y, q) not in qs]
    return miss


def span(qs):
    if not qs:
        return ''
    lo, hi = min(qs), max(qs)
    return f"Q{lo[1]}/{lo[0]} - Q{hi[1]}/{hi[0]}"


def mo(lst):
    return ', '.join(lst) if lst else 'Không'


# số dòng thiếu MST (IN01, IN02)
hd_thieu_mst = 0
for sheet in ['HDDT_Mua_vao', 'HDDT_Ban_ra']:
    for r in list(wbn[sheet].iter_rows(values_only=True))[1:]:
        if r[0] is None:
            continue
        if not r[5] or not r[1]:
            hd_thieu_mst += 1
bk_thieu_mst = 0
for sheet in ['Bang_ke_Mua_vao', 'Bang_ke_Ban_ra']:
    for r in list(wbn[sheet].iter_rows(values_only=True))[1:]:
        if r[0] is None:
            continue
        if not r[6]:
            bk_thieu_mst += 1

miss_hd = missing(hd_q)
miss_bk = missing(bk_q)
miss_gt = missing(gtgt_q)
n_hd = n_hdm + n_hdb
n_bk = n_bkm + n_bkb

# ---------- Trạng thái từng IN (KQ1_Kiem_ke) ----------
# (mã, định dạng, kỳ phủ, kỳ thiếu, số dòng, dòng thiếu MST, bản bổ sung, mức, lý do, trạng thái chuẩn hóa, việc đã làm, dòng loại bỏ, ghi chú)
kiemke = {
    'IN01': ('Excel chuẩn hóa', span(hd_q), mo(miss_hd), n_hd, hd_thieu_mst, 'Chưa xét',
             'Đủ' if not miss_hd else 'Mỏng',
             'Đã nạp từ HĐĐT chuẩn hóa' + ('' if not miss_hd else ', thiếu kỳ ' + mo(miss_hd)),
             'Đã chuẩn hóa (bảng chuẩn hóa)',
             'Chuẩn hóa MST BT6, gộp sheet mua và bán ra, giữ nguyên số dòng',
             0,
             'Bên bán ra: đối tác nằm ở cột người mua. Không xác định được HĐ hủy hay thay thế từ bảng này.'),
    'IN02': ('Excel chuẩn hóa', span(bk_q), mo(miss_bk), n_bk, bk_thieu_mst, 'Chưa xét',
             'Đủ' if not miss_bk else 'Mỏng',
             'Đã nạp từ bảng kê chuẩn hóa' + ('' if not miss_bk else ', thiếu kỳ ' + mo(miss_bk)),
             'Đã chuẩn hóa (bảng chuẩn hóa)',
             'Chuẩn hóa MST BT6, gộp bảng kê mua và bán ra; quý tính lại từ ngày HĐ',
             0,
             'Chưa lọc dòng Tổng cộng và chưa kiểm HĐ hủy.'),
    'IN03': ('XML tờ khai', span(gtgt_q), mo(miss_gt), 34, 0, 'Có',
             'Mỏng' if miss_gt else 'Đủ',
             'Đã nạp 34 tờ khai, 23 kỳ, mỗi kỳ 1 bản mới nhất' + (', thiếu kỳ ' + mo(miss_gt) if miss_gt else ''),
             'Đã nạp từ XML',
             'Lấy tờ khai 01/GTGT, bản bổ sung thay bản gốc cùng kỳ',
             0,
             'Template không có cột ct27, ct28, ct32a, ct40a, ct40b: các chỉ tiêu này có trong XML, chưa đưa vào IN03.'),
    'IN04': ('XML BCTC và TNDN', '2020-2024 (có file)', 'Chưa xác định', None, None, 'Chưa xét',
             'Chưa nhận', 'File BCTC và TNDN có trong 1.1 nhưng chưa nạp vào bản này',
             'Chưa chuẩn hóa', 'Chưa làm', None, 'Cần nạp để chạy nhóm TN và mức A.'),
    'IN05': ('Excel tổng hợp NLD', 'Chưa xác định', 'Chưa xác định', None, None, 'Chưa xét',
             'Chưa nhận', 'Có file trong 1.4 nhưng chưa nạp vào bản này',
             'Chưa chuẩn hóa', 'Chưa làm', None, 'Cần đối chiếu theo 05-1, 05-2, 05/QTT.'),
    'IN07': ('Lập từ IN02', '-', '-', None, None, '-',
             'Chưa nhận', 'Không phải file nhận: lập ở GĐ2 từ danh sách đối tác của IN02',
             'Chưa lập', 'Chưa làm', None, 'Lập khi có IN02 đã chuẩn hóa.'),
    'IN08': ('Excel sổ kế toán', '2020-2025 (file theo năm, TK)', 'Chưa xác định', None, None, 'Chưa xét',
             'Chưa nhận', 'Có file trong 2.1 nhưng chưa nạp vào bản này',
             'Chưa chuẩn hóa', 'Chưa làm', None, ''),
    'IN09': ('Excel kho, giá thành', '2020-2022 (có file TK 152, 154, 155, 156)', 'Chưa xác định', None, None, 'Chưa xét',
             'Chưa nhận', 'Có file trong 2.2 nhưng chưa nạp vào bản này',
             'Chưa chuẩn hóa', 'Chưa làm', None, ''),
    'IN10': ('Excel chi tiền mặt', 'Chưa xác định', 'Chưa xác định', None, None, 'Chưa xét',
             'Chưa nhận', 'Có TK 1111 trong 2.1 nhưng chưa nạp vào bản này',
             'Chưa chuẩn hóa', 'Chưa làm', None, ''),
    'IN11': ('Excel sao kê NH', '2022-2024 (TK 1121)', 'Chưa xác định', None, None, 'Chưa xét',
             'Chưa nhận', 'Có file trong 2.3 nhưng chưa nạp vào bản này',
             'Chưa chuẩn hóa', 'Chưa làm', None, 'Có 2020 và 2021 theo dạng sổ tiền gửi.'),
    'IN12': ('-', '-', '-', None, None, '-',
             'Thiếu', 'Chưa thấy file giao dịch liên kết trong hồ sơ',
             'Chưa có', 'Chưa làm', None, 'NNT bổ sung nếu có giao dịch liên kết.'),
    'IN13': ('Excel sổ 511, 632', 'Chưa xác định', 'Chưa xác định', None, None, 'Chưa xét',
             'Chưa nhận', 'Có TK 511 trong 2.1, chưa thấy đủ TK 632 để đối chiếu',
             'Chưa chuẩn hóa', 'Chưa làm', None, ''),
    'IN14': ('-', '-', '-', None, None, '-',
             'Thiếu', 'Chưa có file TMS (1.3 chỉ có PTDN01 và PTDN02)',
             'Chưa có', 'Chưa làm', None, 'Nguồn CQT: cán bộ trích từ TMS.'),
}

# ---------- 80 quy tắc ----------
ALL_IN = [f"IN{n:02d}" for n in range(0, 15)]


def expand(text):
    codes = set()
    for m in re.finditer(r'IN(\d\d)\s*[–-]\s*IN(\d\d)', text):
        for k in range(int(m.group(1)), int(m.group(2)) + 1):
            codes.add(f"IN{k:02d}")
    text2 = re.sub(r'IN\d\d\s*[–-]\s*IN\d\d', '', text)
    codes |= set(re.findall(r'IN\d\d', text2))
    return codes


SRC_OF = {
    'IN04': '1.1 BCTC và TNDN XML (chưa nạp)',
    'IN05': '1.4 tổng hợp NLD (chưa nạp)',
    'IN07': 'Lập từ IN02 (GĐ2)',
    'IN08': '2.1 sổ kế toán (chưa nạp)',
    'IN09': '2.2 kho, giá thành (chưa nạp)',
    'IN10': '2.1 TK 1111 (chưa nạp)',
    'IN11': '2.3 sao kê ngân hàng (chưa nạp)',
    'IN12': 'Chưa thấy file GDLK',
    'IN13': '2.1 TK 511, thiếu TK 632 (chưa nạp)',
    'IN14': 'Chưa thấy file TMS',
}

wb = openpyxl.load_workbook(TPL + "/KQ1.3_Danh_gia_ho_so.xlsx")
ws = wb['KQ1_Kha_nang_phan_tich']
rules = []
for r in range(10, 90):
    code = ws.cell(r, 1).value
    if not code:
        continue
    need = expand(str(ws.cell(r, 4).value or ''))
    miss = sorted(need - LOADED - {'IN00'})
    have = need & LOADED
    if not need:
        status = 'Chạy ngay'
    elif not miss:
        status = 'Chạy ngay'
    elif have:
        status = 'Chạy một phần'
    else:
        status = 'Bị chặn'
    rules.append((r, code, need, miss, status))

n_full = sum(1 for x in rules if x[4] == 'Chạy ngay')
n_part = sum(1 for x in rules if x[4] == 'Chạy một phần')
n_block = sum(1 for x in rules if x[4] == 'Bị chặn')

for (r, code, need, miss, status) in rules:
    ws.cell(r, 8).value = status
    ws.cell(r, 9).value = '; '.join(sorted({SRC_OF[m] for m in miss if m in SRC_OF})) or None
    ws.cell(r, 10).value = ', '.join(miss) or None
    if status == 'Chạy ngay':
        hint = 'Chạy với dữ liệu hiện có'
    elif status == 'Chạy một phần':
        hint = 'Chạy phần có IN đã nạp, chờ ' + ', '.join(miss)
    else:
        hint = 'Chờ nạp ' + ', '.join(miss)
    ws.cell(r, 11).value = hint

# ---------- Đề nghị bổ sung: mở khóa quy tắc ----------
unlock = defaultdict(list)
for (r, code, need, miss, status) in rules:
    if len(miss) == 1 and status != 'Chạy ngay':
        unlock[miss[0]].append(code)
cands = []
DOC = {
    'IN03': ('Tờ khai GTGT quý 4/2025 (hạn nộp 30/01/2026)', 'Nguồn CQT: cán bộ trích từ hệ thống', 'IN03'),
    'IN04': ('BCTC và tờ khai quyết toán TNDN 2020-2024', 'Nguồn CQT: có trong 1.1, nạp vào bản sau', 'IN04'),
    'IN05': ('Người lao động và quyết toán TNCN (05-1, 05-2, 05/QTT)', 'Nguồn CQT: có trong 1.4, nạp vào bản sau', 'IN05'),
    'IN14': ('Lịch sử nghĩa vụ thuế từ TMS', 'Nguồn CQT: cán bộ trích từ TMS, chưa có file', 'IN14'),
    'IN08': ('Sổ kế toán theo tháng và tài khoản', 'Nguồn DN: có trong 2.1, nạp vào bản sau', 'IN08'),
    'IN09': ('Kho, giá thành, định mức', 'Nguồn DN: có trong 2.2, nạp vào bản sau', 'IN09'),
    'IN10': ('Chi tiền mặt TK 111', 'Nguồn DN: có trong 2.1, nạp vào bản sau', 'IN10'),
    'IN11': ('Sao kê ngân hàng', 'Nguồn DN: có trong 2.3, nạp vào bản sau', 'IN11'),
    'IN12': ('Giao dịch liên kết', 'Nguồn DN: NNT bổ sung, chưa thấy file', 'IN12'),
    'IN13': ('Sổ chi tiết 511 và 632', 'Nguồn DN: TK 511 có trong 2.1, cần thêm TK 632', 'IN13'),
}
for m, codes in unlock.items():
    if m in DOC:
        cands.append((len(codes), m, codes))
cands.sort(key=lambda x: -x[0])
# IN03 thiếu kỳ: đưa lên đầu vì là kỳ kê khai đã đến hạn
cands_final = []
cands_final.append((len(unlock.get('IN03', [])), 'IN03', unlock.get('IN03', [])))
for c in cands:
    if c[1] != 'IN03':
        cands_final.append(c)

wsd = wb['KQ1_De_nghi_bo_sung']
row = 10
for i, (n, m, codes) in enumerate(cands_final, 1):
    name, huong, mt = DOC[m]
    vals = [i, name, m, DOC[m][1].split(':')[0].replace('Nguồn ', ''), huong,
            len(codes), ', '.join(sorted(codes)) if codes else '-', 'Quy trình 1.4, bước 1c.3']
    for c, v in enumerate(vals, 1):
        wsd.cell(row, c).value = v
    row += 1

# ---------- Ghi KQ1_Kiem_ke ----------
wsk = wb['KQ1_Kiem_ke']
order = ['IN01', 'IN02', 'IN03', 'IN04', 'IN05', 'IN07', 'IN08', 'IN09', 'IN10', 'IN11', 'IN12', 'IN13', 'IN14']
for i, code in enumerate(order):
    r = 10 + i
    assert wsk.cell(r, 2).value == code, (r, wsk.cell(r, 2).value, code)
    fmt, phu, thieu, so, mst_thieu, bs, muc, ly, trang, vc, loai, gc = kiemke[code]
    vals = {6: fmt, 7: phu, 8: thieu, 9: so, 10: mst_thieu, 11: bs, 12: muc, 13: ly, 14: trang, 15: vc, 16: loai, 17: gc}
    for c, v in vals.items():
        wsk.cell(r, c).value = v

# ---------- Header blocks ----------


def put_after_label(ws, label, value, max_row):
    for row_ in ws.iter_rows(min_row=1, max_row=max_row):
        for c in row_:
            if isinstance(c.value, str) and c.value.strip().startswith(label):
                col_end = c.column
                for mr in ws.merged_cells.ranges:
                    if mr.min_row <= c.row <= mr.max_row and mr.min_col <= c.column <= mr.max_col:
                        col_end = mr.max_col
                ws.cell(c.row, col_end + 1).value = value
                return
    raise KeyError(label)


MUC = 'Chưa đạt A (thiếu IN14; IN04, IN05 chưa nạp)'
TIEN_DO = f"{sum(1 for v in kiemke.values() if v[6]=='Đủ')} | {sum(1 for v in kiemke.values() if v[6]=='Mỏng')} | {sum(1 for v in kiemke.values() if v[6]=='Thiếu')} | {sum(1 for v in kiemke.values() if v[6]=='Chưa nhận')}"
put_after_label(wsk, 'Mã số thuế', MST, 7)
put_after_label(wsk, 'Tên người nộp thuế', TEN, 7)
put_after_label(wsk, 'Kỳ kiểm tra', '2020-2025 (theo dữ liệu nhận, chưa xác nhận kỳ kiểm tra)', 7)
put_after_label(wsk, 'Mức hồ sơ', MUC, 7)
put_after_label(wsk, 'Tiến độ', TIEN_DO, 7)
put_after_label(wsk, 'Ngày nhận hồ sơ gần nhất', 'Chưa có dữ liệu ngày nhận', 7)
put_after_label(wsk, 'Phiên bản kết quả', 'v2', 7)
put_after_label(wsk, 'Phiên bản biểu mẫu', 'v1.4', 7)
put_after_label(wsk, 'Ngày chạy', '2026-11-27', 7)
put_after_label(wsk, 'Dữ liệu công ty', 'Một phần (IN02 đã nạp; IN08-IN13 chưa nạp)', 7)
put_after_label(wsk, 'Tệp được phép phân tích tiếp', 'KQ2.1 một phần (IN01, IN02, IN03); KQ2.2 chưa', 7)
put_after_label(wsk, 'Ghi chú', 'Mức A chưa đạt do thiếu IN14. Mức A-E theo cổng quy trình 1.4, mục 4.1.', 7)

wsr = wb['KQ1_Kha_nang_phan_tich']
put_after_label(wsr, 'Mã số thuế', MST, 5)
put_after_label(wsr, 'Kỳ kiểm tra', '2020-2025', 5)
put_after_label(wsr, 'Số quy tắc: Chạy ngay', str(n_full), 5)
put_after_label(wsr, 'Chạy một phần | Bị chặn', f"{n_part} | {n_block}", 5)
put_after_label(wsr, 'Phiên bản kết quả', 'v2', 5)
put_after_label(wsr, 'Phiên bản biểu mẫu', 'v1.4', 5)
put_after_label(wsr, 'Ngày chạy', '2026-11-27', 5)

wsd2 = wb['KQ1_De_nghi_bo_sung']
put_after_label(wsd2, 'Mã số thuế', MST, 3)
put_after_label(wsd2, 'Kỳ kiểm tra', '2020-2025', 3)
put_after_label(wsd2, 'Phiên bản kết quả', 'v2', 3)
put_after_label(wsd2, 'Ngày chạy', '2026-11-27', 3)

out = OUT + "/KQ1.3_Danh_gia_ho_so_3603698904_2020-2025_v2.xlsx"
wb.save(out)
print('saved', out)
print('quy tắc: chạy ngay', n_full, 'một phần', n_part, 'bị chặn', n_block)
print('IN01 quý thiếu', miss_hd, 'IN02 quý thiếu', miss_bk, 'IN03 quý thiếu', miss_gt)
print('mở khóa:', {k: len(v) for k, v in unlock.items()})
print('tiến độ', TIEN_DO)
