"""Chuyển .xls nguồn (chỉ đọc) sang .xlsx bản sao trong scratchpad. Không sửa file gốc."""
import sys
from pathlib import Path
import xlrd
import openpyxl

root = Path(sys.argv[1])
out = Path(sys.argv[2])
out.mkdir(parents=True, exist_ok=True)
ok, bad = [], []
for p in root.rglob("*.xls"):
    if p.name.upper().startswith("PTDN"):
        continue
    rel = str(p.relative_to(root)).replace("/", "_").replace("\\", "_")
    dst = out / (rel + "x")
    try:
        bk = xlrd.open_workbook(str(p))
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sh in bk.sheets():
            ws = wb.create_sheet(sh.name[:31])
            for r in range(sh.nrows):
                for c in range(sh.ncols):
                    v = sh.cell_value(r, c)
                    if v != "":
                        ws.cell(r + 1, c + 1, v)
        wb.save(str(dst))
        ok.append(str(p.relative_to(root)))
    except Exception as e:  # ghi nhận, không dừng
        bad.append((str(p.relative_to(root)), str(e)[:100]))
print("converted", len(ok))
print("failed", len(bad))
for b in bad:
    print("  FAIL", b)
