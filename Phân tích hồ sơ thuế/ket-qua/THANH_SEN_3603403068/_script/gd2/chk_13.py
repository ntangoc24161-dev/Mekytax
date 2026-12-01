import openpyxl
import build_kq22 as k

wb = openpyxl.load_workbook(k.OUT / "KQ1.3_Danh_gia_ho_so_3603403068_2024-2025_v2.xlsx")
for s in wb:
    print("##", s.title, s.max_row)
    last = 9 if s.title != "KQ1_De_nghi_bo_sung" else s.max_row
    for row in s.iter_rows(max_row=min(last, s.max_row)):
        v = [f"{c.coordinate}={str(c.value)[:70]}" for c in row if c.value is not None]
        if v:
            print(" ", " | ".join(v))
    if s.title == "KQ1_Kiem_ke":
        for r in range(10, 24):
            print("  ", s[f"B{r}"].value, s[f"I{r}"].value, s[f"L{r}"].value, str(s[f"H{r}"].value)[:30], str(s[f"N{r}"].value)[:25])
g = openpyxl.load_workbook(k.OUT / "KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v5.xlsx")
w = g["7_Lech_HDDT_BangKe"]
for row in w.iter_rows():
    v = [str(c.value)[:26] for c in row[:8]]
    if row[0].row in (1, 2, 3, 4) or "Số HĐ" in v[0] or "HĐ cùng" in v[0] or "Dòng mua" in v[0] or (row[0].row > 14 and row[0].row < 19) or row[0].row > w.max_row - 4:
        print(row[0].row, v)
