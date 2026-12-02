import openpyxl
import pathlib
import build_kq22 as k

wb0 = openpyxl.load_workbook(k.K11, read_only=True)
rel = None
for r in wb0["IN01_HDDT"].iter_rows(min_row=3, values_only=True):
    if r[0] == "MUA":
        rel = r[-1]
        break
import danhba
raw = pathlib.Path(danhba.SRC).parents[2]
src = raw / rel
print("raw exists", src.exists(), src)
if src.exists():
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    for s in wb:
        head = []
        for row in s.iter_rows(values_only=True):
            v = [str(x) for x in row if x not in (None, "")]
            if not head and any("Số hóa đơn" in x or "Số HĐ" in x for x in v):
                head = list(row)
                print(s.title, v)
            elif head and any(str(x) in ("829", "515", "846") for x in row) and any(str(x).replace("-", "") in ("6400301806", "3002166133", "2200729805") for x in row):
                print("  ", {h: x for h, x in zip(head, row) if x not in (None, "")})

kq = openpyxl.load_workbook(k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx")
for name, rows in (("KQ2_Doi_chieu_GTGT", (2, 3, 4, 5, 6, 7, 8, 156, 157, 160)), ("KQ2_NCC_mua_vao", (6, 12, 14, 15, 18, 19, 20, 192, 200, 201, 202, 203, 204, 213, 214, 227, 228)),
                   ("KQ2_Tong_hop_co", (10, 12, 13, 14, 15))):
    s = kq[name]
    print("##", name, s.max_row, s.max_column)
    for r in rows:
        print(r, [f"{c.column_letter}={str(c.value)[:48]}" for c in s[r] if c.value is not None][:30])
