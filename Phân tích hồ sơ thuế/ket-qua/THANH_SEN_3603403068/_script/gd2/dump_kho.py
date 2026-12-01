import openpyxl
from collections import defaultdict
import build_kq22 as k

p = k.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
s = wb["KQ2_Kho_Gia_thanh"]
for i, row in enumerate(s.iter_rows(values_only=True), 1):
    v = [str(round(x, 4) if isinstance(x, float) else x)[:34] for x in row if x not in (None, "")]
    if v:
        print(i, " | ".join(v))
w = openpyxl.load_workbook(k.K12, read_only=True)["IN09_Kho_GiaThanh"]
rows = list(w.iter_rows(min_row=2, values_only=True))
head = rows[0]
print("IN09 cot:", head)
d = [dict(zip(head, r)) for r in rows[1:]]
print("so dong", len(d))
g = defaultdict(lambda: defaultdict(float))
num = [c for c in head if any(t in str(c) for t in ("Ton", "Nhap", "Xuat", "SL", "TT", "GT"))]
key = [c for c in head if str(c).lower().startswith(("nam", "kho", "loai", "bang", "tk", "nguon"))]
print("so:", num, "| khoa:", key)
for x in d:
    gk = tuple(str(x.get(c)) for c in key[:3])
    g[gk]["dong"] += 1
    for c in num:
        if isinstance(x.get(c), (int, float)):
            g[gk][c] += x[c]
    for c in num:
        if "Ton" in str(c) and isinstance(x.get(c), (int, float)) and x[c] < 0:
            g[gk]["am_" + c] += 1
for gk, v in sorted(g.items()):
    print(gk, {a: round(b) for a, b in v.items()})
print(d[0])
