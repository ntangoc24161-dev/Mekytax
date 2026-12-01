import openpyxl
import build_kq22 as k
import build_kq21 as g

w = openpyxl.load_workbook(k.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx")["KQ2_CongNo_DoiTuong"]
mode = None
for row in w.iter_rows(values_only=True):
    a = str(row[0] or "")
    if a[:3] in ("B. ", "C. ", "D. "):
        mode = a[0]
    if mode in ("B", "C") and isinstance(row[0], int):
        y, ma, ten, dkn, dkc, psn, psc, ckn, ckc, hd = row[:10]
        ghi = psn if mode == "B" else psc
        if (ghi and hd is None) or (hd is not None and abs(ghi - hd) > 1000 and (mode == "B" or ghi > hd)):
            print(mode, y, ma, str(ten)[:46], f"ghi {ghi:,.0f}", "HDDT", "-" if hd is None else f"{hd:,.0f}")
print("--- ban theo khach")
seen = {}
for x in g.invoices(k.K11, "IN01_HDDT", "BAN"):
    key = (int(x["Nam"]), str(x["MST_DoiTac_chuan"]), str(x["Ten_NM"])[:46])
    seen[key] = seen.get(key, 0) + float(x["GT_chua_thue"] or 0) + float(x["Thue_GTGT"] or 0)
for key, v in sorted(seen.items()):
    print(key, f"{v:,.0f}")
