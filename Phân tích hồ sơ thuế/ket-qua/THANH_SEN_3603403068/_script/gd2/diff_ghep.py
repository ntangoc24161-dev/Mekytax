import openpyxl, build_kq22 as k
a = openpyxl.load_workbook("KQ2.2_truoc_ghep.xlsx")
b = openpyxl.load_workbook(k.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx")
for name in b.sheetnames:
    x, y = a[name], b[name]
    d = []
    for row in range(1, max(x.max_row, y.max_row) + 1):
        for col in range(1, max(x.max_column, y.max_column) + 1):
            p, q = x.cell(row, col).value, y.cell(row, col).value
            if p != q:
                d.append((row, col, p, q))
    print(name, "o khac:", len(d))
    if name == "KQ2_CongNo_DoiTuong":
        for row in sorted({r for r, *_ in d}):
            print("  ", row, y.cell(row, 1).value, y.cell(row, 2).value, "| HDDT", x.cell(row, 10).value, "->", y.cell(row, 10).value, "| co", x.cell(row, 12).value, "->", y.cell(row, 12).value)
