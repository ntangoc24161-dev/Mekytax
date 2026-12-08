# -*- coding: utf-8 -*-
import sys
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding="utf-8")


def lp(p):
    s = str(p)
    return s if s.startswith("\\\\?\\") else "\\\\?\\" + s


fp = (
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH"
    r"\THANH_THANH_PHUONG_3600840461\0. BIEN BAN\Bang tinh.xlsx"
)
wb = load_workbook(lp(fp), data_only=False)

print("===== CDKT merged =====")
ws = wb["CDKT"]
print(list(ws.merged_cells.ranges))

print("\n===== CDKT codes + J-O =====")
for r in range(11, 110):
    h = ws.cell(r, 8).value
    d = ws.cell(r, 4).value
    row = [ws.cell(r, c).value for c in (10, 11, 12, 13, 14, 15)]
    has_num = any(isinstance(x, (int, float)) and x not in (0, 0.0) for x in row if x is not None)
    if h or has_num:
        ten = (str(d)[:48] if d else "")
        print(f"r{r:3} H={str(h):6} {ten:48} J-O={row}")

print("\n===== CĐKT other sheet =====")
for n in wb.sheetnames:
    if "CĐKT" in n or n.replace(" ", "") == "CĐKT":
        print("name repr", repr(n))
        w2 = wb[n]
        print("max", w2.max_row, w2.max_column, "merged", list(w2.merged_cells.ranges)[:20])
        for r in range(1, 25):
            vals = []
            for c in range(1, 20):
                v = w2.cell(r, c).value
                if v is not None:
                    vals.append(f"{get_column_letter(c)}={v!r}"[:70])
            if vals:
                print(r, " | ".join(vals[:10]))

print("\n===== EBITDA =====")
we = wb["EBITDA"]
print("max", we.max_row, we.max_column)
print("merged", list(we.merged_cells.ranges))
for r in range(1, min(we.max_row or 1, 80) + 1):
    vals = []
    for c in range(1, min(we.max_column or 1, 20) + 1):
        v = we.cell(r, c).value
        if v is not None:
            vals.append(f"{get_column_letter(c)}={v!r}"[:90])
    if vals:
        print(r, " | ".join(vals[:12]))
