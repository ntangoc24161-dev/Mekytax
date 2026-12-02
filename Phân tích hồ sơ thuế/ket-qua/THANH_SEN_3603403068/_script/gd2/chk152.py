"""Kiểm số TK 152 năm 2025: trong KQ2.2 và ở nguồn (chỉ đọc)."""
import openpyxl
import build_kq22 as k
import build_books as m

w = openpyxl.load_workbook(k.DST)["KQ2_Kho_Gia_thanh"]
v = openpyxl.load_workbook(k.DST, data_only=True)["KQ2_Kho_Gia_thanh"]
print("--- trong file KQ2.2")
for r in (6, 7, 8, 33, 34, 35):
    out = []
    for c in range(1, 10):
        x = w.cell(r, c).value
        out.append(f"=ct({v.cell(r, c).value})" if str(x).startswith("=") else str(x)[:22])
    print(r, out)
print("--- bang can doi tai khoan 2025")
for r in m.rows_of(m.find_file(m.F21, 2025, "can_doi")):
    s = [str(x) for x in r if str(x).strip()]
    if s and s[0].strip().startswith(("15", "Số", "Tài")):
        print("  ", s[:9])
items, tot = m.parse_ton_kho(m.find_file(m.F22, 2025, "ton_kho"), 2025)
print("--- ton kho 2025: mat hang", len(items), "| con ton cuoi ky:", sum(1 for i in items if abs(i["nums"][6]) > 0.001 or abs(i["nums"][7]) > 1))
print("dong tong (DK SL, DK TT, Nhap SL, Nhap TT, Xuat SL, Xuat TT, CK SL, CK TT):", [f"{x:,.0f}" for x in tot])
tx = m.parse_so_cai(m.find_file(m.F21, 2025, "s03b"), 2025)["152"]
print("so cai 152: dau ky", tx["dk"], "cuoi ky", tx["ck"])
out_ = sorted([t for t in tx["txn"] if t["co"]], key=lambda t: -t["co"])
print("--- 6 but toan xuat 152 lon nhat")
for t in out_[:6]:
    print("  ", t["gs"], t["ct"], f"{t['co']:,.0f}", "TKDU", t["tkdu"], t["dg"][:80])
dec = [t for t in out_ if t["gs"].month == 12]
print("xuat thang 12:", len(dec), "but toan,", f"{sum(t['co'] for t in dec):,.0f}", "| rieng ngay 31/12:", f"{sum(t['co'] for t in dec if t['gs'].day == 31):,.0f}")
