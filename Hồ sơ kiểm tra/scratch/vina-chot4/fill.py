import re
import sys,shutil,datetime; sys.stdout.reconfigure(encoding="utf-8")
from copy import copy
import openpyxl
d=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN"
p=d+r"\Bang tinh.xlsx"
shutil.copy2(p,d+r"\Bang tinh.bak-truoc-do-bang-ke-cpqlkd-20261218.xlsx")
wb=openpyxl.load_workbook(p)
s1=wb["BANG KE KO HOP LE "]; s2=wb["BANG KE KO HOP LE  (2)"]

# 1. doi tieu de
s1["A4"]="BẢNG KÊ HÓA ĐƠN, CHỨNG TỪ KHÔNG PHỤC VỤ SẢN XUẤT KINH DOANH  (CHI PHÍ QUẢN LÝ KINH DOANH)\n"

# 2. copy style + value rows 12-19 tu sheet (2)
for r in range(12,20):
    s1.row_dimensions[r].hidden=False
    s1.row_dimensions[r].height=s2.row_dimensions[r].height
    for c in range(1,10):
        a=s2.cell(r,c); b=s1.cell(r,c)
        b.value=a.value
        b._style=copy(a._style)
# sua lai cong thuc cong
s1["G15"]="=SUM(G13:G14)"; s1["H15"]="=SUM(H13:H14)"
s1["G18"]="=SUM(G17:G17)"; s1["H18"]="=SUM(H17:H17)"
s1["G19"]="=G15+G18";      s1["H19"]="=H15+H18"

# merge giong sheet (2) cho vung 12-19
for rng in ("A12:F12","A15:F15","A16:F16","A18:F18","A19:F19"):
    try: s1.merge_cells(rng)
    except Exception as e: print("merge",rng,e)

# 3. an cac dong trong con lai, bo khoi TONG CONG + chu ky cu o 132-135
for r in range(20,132):
    s1.row_dimensions[r].hidden=True
for rng in [str(m) for m in list(s1.merged_cells.ranges)]:
    r0=int(re.sub(r"[A-Z]","",rng.split(":")[0]))
    if r0>=132: s1.unmerge_cells(rng)
for r in range(132,136):
    for c in range(1,10):
        s1.cell(r,c).value=None
    s1.row_dimensions[r].hidden=True

# 4. khoi ky moi o 21-22 (giong sheet (2))
s1.row_dimensions[20].hidden=False
for r in (21,22):
    s1.row_dimensions[r].hidden=False
    s1.row_dimensions[r].height=s2.row_dimensions[r].height
    for c in range(1,10):
        a=s2.cell(r,c); b=s1.cell(r,c)
        b.value=a.value; b._style=copy(a._style)
for rng in ("A21:D21","E21:I21","A22:D22","E22:F22","G22:I22"):
    try: s1.merge_cells(rng)
    except Exception as e: print("merge",rng,e)
wb.save(p)
print("saved")

wb2=openpyxl.load_workbook(p)
w=wb2["BANG KE KO HOP LE "]
print("A4:",repr(w["A4"].value))
for r in range(10,23):
    print(r,[w.cell(r,c).value for c in range(1,10)],"hidden",w.row_dimensions[r].hidden)
