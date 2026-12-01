import openpyxl
import build_kq22 as k

p = k.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
wb = openpyxl.load_workbook(p)
v = openpyxl.load_workbook(p, data_only=True)
s, sv = wb["KQ2_Cong_no_Tien_mat"], v["KQ2_Cong_no_Tien_mat"]
print(s.max_row, s.max_column)
for r in range(1, s.max_row + 1):
    row = [(c.column_letter, c.value, sv[c.coordinate].value) for c in s[r] if c.value is not None]
    if row:
        print(r, " | ".join(f"{L}={str(val)[:38]}" + (f" ->{str(cv)[:18]}" if str(val).startswith("=") else "") for L, val, cv in row[:12]))
    if r > 75 and r % 1 == 0 and r > 130:
        break
print("## Tong hop co")
for row in v["KQ2_Tong_hop_co"].iter_rows(values_only=True):
    if any("Cong_no" in str(x) for x in row if x):
        print([str(x)[:60] for x in row])
w = openpyxl.load_workbook(k.K12, read_only=True)
print(w.sheetnames)
for name in w.sheetnames:
    if name.startswith(("IN08", "IN11", "IN10", "IN13")):
        rows = list(w[name].iter_rows(min_row=2, max_row=4, values_only=True))
        print(name, w[name].max_row, rows[0])
        print("    ", rows[1])
