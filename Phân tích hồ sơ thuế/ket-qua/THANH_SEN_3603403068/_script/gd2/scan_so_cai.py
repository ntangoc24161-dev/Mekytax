"""Quét các khối tài khoản trong Sổ cái S03b (chỉ đọc)."""
import re
import sys
from pathlib import Path
import xlrd

RAW = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet")

for f in sys.argv[1:]:
    p = RAW / f
    bk = xlrd.open_workbook(str(p))
    sh = bk.sheet_by_index(0)
    print("=====", f, "nrows", sh.nrows, "sheets", bk.nsheets)
    blocks = []
    for r in range(sh.nrows):
        a = str(sh.cell_value(r, 0))
        if "Tài khoản" in a or "Tài khoản:" in a:
            blocks.append((r + 1, [str(sh.cell_value(r, c))[:40] for c in range(sh.ncols) if str(sh.cell_value(r, c)).strip()]))
    print("so khoi tai khoan:", len(blocks))
    for b in blocks[:60]:
        print("  ", b)
    # dong cuoi
    print("--- 6 dong cuoi:")
    for r in range(max(0, sh.nrows - 6), sh.nrows):
        print("  ", r + 1, [str(sh.cell_value(r, c))[:30] for c in range(sh.ncols) if str(sh.cell_value(r, c)).strip()])
