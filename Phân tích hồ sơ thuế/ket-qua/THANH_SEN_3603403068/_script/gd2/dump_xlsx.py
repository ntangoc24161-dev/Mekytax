"""Xem nội dung một file xlsx (chỉ đọc). Dùng: python dump_xlsx.py <file> [sheet ...]"""
import sys
import openpyxl

path = sys.argv[1]
sheets = sys.argv[2:]
wb = openpyxl.load_workbook(path)
for ws in wb.worksheets:
    if sheets and ws.title not in sheets:
        print("==", ws.title, ws.max_row, "x", ws.max_column, "(bỏ qua)")
        continue
    print("==", ws.title, ws.max_row, "x", ws.max_column)
    for row in ws.iter_rows():
        vals = [f"{c.coordinate}={str(c.value)[:60]}" for c in row if c.value not in (None, "")]
        if vals:
            print("  ", " | ".join(vals))
