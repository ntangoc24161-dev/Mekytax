# -*- coding: utf-8 -*-
import io, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

P = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
log = io.open("scratch/vina-bangke/ketqua.txt", "w", encoding="utf-8")
wb = openpyxl.load_workbook(P)

thin = Side(style="thin")
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
def F(b=False): return Font(name="Times New Roman", size=13, bold=b)
C = Alignment(horizontal="center", vertical="center", wrap_text=True)
L = Alignment(horizontal="left", vertical="center", wrap_text=True)
R = Alignment(horizontal="right", vertical="center")
MONEY = '#,##0'

def wipe(ws, r1, r2, keep_style=False):
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= r1 and rng.max_row <= r2:
            ws.unmerge_cells(str(rng))
    for r in range(r1, r2 + 1):
        for c in range(1, 15):
            cl = ws.cell(row=r, column=c)
            cl.value = None
            if not keep_style:
                cl.border = Border(); cl.font = Font(); cl.alignment = Alignment(); cl.number_format = 'General'

# ===== Sheet 2: CHI PHI QUAN LY KINH DOANH (dung cho vu Vina) =====
ws = wb['BANG KE KO HOP LE  (2)']
ws['B6'] = '=KQKDSXKD!F7'
ws['B7'] = '=KQKDSXKD!F6'
wipe(ws, 12, 152)

PTH = 'CÔNG TY TNHH MỘT THÀNH VIÊN THƯƠNG MẠI DỊCH VỤ PHÚ THỊNH HƯNG'
TGDD = 'CHI NHÁNH CÔNG TY CỔ PHẦN THẾ GIỚI DI ĐỘNG'
rows = [
    ('year', 'Năm 2024', 12),
    ('data', (1, '5219', datetime.datetime(2024, 3, 7), PTH, '3701629659', 'Tủ lạnh', 12900000, 1290000, 'Không phục vụ SXKD'), 13),
    ('data', (2, '20687', datetime.datetime(2024, 8, 23), PTH, '3701629659', 'Tủ mát Sanaky VH 168KL', 5627273, 562727, 'Không phục vụ SXKD'), 14),
    ('sum',  ('Cộng năm 2024', '=SUM(G13:G14)', '=SUM(H13:H14)'), 15),
    ('year', 'Năm 2025', 16),
    ('data', (3, '1884157', datetime.datetime(2025, 11, 4), TGDD, '0303217354-004', 'vivo Y04 (4-64GB) - Vàng Trắng', 2722222, 217778, 'Không phục vụ SXKD'), 17),
    ('sum',  ('Cộng năm 2025', '=SUM(G17:G17)', '=SUM(H17:H17)'), 18),
    ('sum',  ('TỔNG CỘNG', '=G15+G18', '=H15+H18'), 19),
]
for kind, val, r in rows:
    if kind in ('year', 'sum'):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        a = ws.cell(row=r, column=1)
        a.value = val if kind == 'year' else val[0]
        a.font = F(True); a.alignment = C
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = BD
        for c, v in ((7, None if kind == 'year' else val[1]), (8, None if kind == 'year' else val[2])):
            cl = ws.cell(row=r, column=c)
            if kind == 'year':
                cl.value = 0
            else:
                cl.value = v
            cl.font = F(True); cl.alignment = R; cl.number_format = MONEY; cl.border = BD
        cl = ws.cell(row=r, column=9); cl.border = BD; cl.font = F(True)
        if kind == 'year':
            ws.cell(row=r, column=7).value = None
            ws.cell(row=r, column=8).value = None
    else:
        stt, so, ngay, ten, mst, mh, tien, vat, gc = val
        vals = [stt, so, ngay, ten, mst, mh, tien, vat, gc]
        for i, v in enumerate(vals, start=1):
            cl = ws.cell(row=r, column=i)
            cl.value = v
            cl.font = F(False)
            cl.border = BD
            cl.alignment = L if i in (4, 6, 9) else (R if i in (7, 8) else C)
            if i == 3:
                cl.number_format = 'dd/mm/yyyy'
            elif i in (7, 8):
                cl.number_format = MONEY
            elif i == 5:
                cl.number_format = '@'
# khoi chu ky
ws.merge_cells('A21:D21'); ws.merge_cells('E21:I21')
ws['A21'] = '=B6'; ws['E21'] = 'Đoàn Kiểm Tra'
ws.merge_cells('A22:D22'); ws.merge_cells('E22:F22'); ws.merge_cells('G22:I22')
ws['A22'] = 'Giám đốc'; ws['E22'] = 'Thành viên'; ws['G22'] = 'Trưởng đoàn'
for ref in ('A21', 'E21', 'A22', 'E22', 'G22'):
    ws[ref].font = F(True); ws[ref].alignment = C

# ===== Sheet 1: GIA VON - vu nay khong dieu chinh gia von, don sach =====
ws1 = wb['BANG KE KO HOP LE ']
ws1['B6'] = '=KQKDSXKD!F7'
ws1['B7'] = '=KQKDSXKD!F6'
wipe(ws1, 12, 131)
ws1.merge_cells('A132:F132')
ws1['A132'] = 'TỔNG CỘNG'; ws1['A132'].font = F(True); ws1['A132'].alignment = C
for c in range(1, 7):
    ws1.cell(row=132, column=c).border = BD
for c in (7, 8):
    cl = ws1.cell(row=132, column=c); cl.value = 0; cl.font = F(True); cl.alignment = R; cl.number_format = MONEY; cl.border = BD
ws1.cell(row=132, column=9).border = BD
ws1['A134'] = '=B6'

# ===== DTCHEP: noi so lieu vao bang ke thay cho go cung =====
d = wb['DTCHEP']
d['E314'] = "=-'BANG KE KO HOP LE  (2)'!G15"
d['E344'] = "=-'BANG KE KO HOP LE  (2)'!G18"
d['E305'] = "='BANG KE KO HOP LE  (2)'!H15"
d['E335'] = "='BANG KE KO HOP LE  (2)'!H18"
d['E331'] = 0

# ===== TINH PHAT: noi GTGT theo quy + sua dong tong thieu nam 2025 =====
t = wb['TINH PHAT + CHAM NOP (C T)']
t['C58'] = "='BANG KE KO HOP LE  (2)'!H13"
t['C60'] = "='BANG KE KO HOP LE  (2)'!H14"
t['C66'] = "='BANG KE KO HOP LE  (2)'!H17"
base = "47+{0}52+{0}57+{0}42+{0}37+{0}32+{0}7+{0}12+{0}17+{0}22+{0}27+{0}62"
for col in ('C', 'G', 'H', 'I', 'L'):
    t[col + '67'] = '=' + col + base.format(col)

wb.save(P)
log.write("Da ghi xong %s\n" % P)
log.close()
print("OK")
