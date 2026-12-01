"""Xem cấu trúc các sổ nguồn IN08-IN11, IN13 (chỉ đọc)."""
import sys
from pathlib import Path
import xlrd
import openpyxl

RAW = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\2. HO SO NNT CUNG CAP")

FILES = sys.argv[1:]


def show_rows(name, rows, n=14):
    print(f"  -- sheet {name}: {len(rows)} dong")
    shown = 0
    for i, r in enumerate(rows, 1):
        vals = [str(v)[:28] for v in r if v not in (None, "")]
        if not vals:
            continue
        print(f"    {i:>3}: {vals[:14]}")
        shown += 1
        if shown >= n:
            break


for f in FILES:
    p = RAW / f
    print("=====", f)
    if p.suffix.lower() == ".xls":
        bk = xlrd.open_workbook(str(p))
        for sh in bk.sheets():
            rows = [sh.row_values(r) for r in range(sh.nrows)]
            show_rows(sh.name, rows)
    else:
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            show_rows(ws.title, rows)
