import build_kq22 as k
import build_kq21 as g

keys = ["HẢI NGỌC", "LIỄU PHÚ VINH", "PHÚ TỨ", "DDD", "M&E", "XỬ LÝ NƯỚC THẢI VIỆT NAM", "THÉP THANH HÒA", "Oanh H", "PHONG KIỀU"]
t = k.m.parse_so_cai(k.m.find_file(k.m.F21, 2025, "s03b"), 2025)["331"]["txn"]
inv = g.invoices(k.K11, "IN01_HDDT", "MUA")
for key in keys:
    u = key.upper()
    rows = [x for x in t if u in x["dg"].upper()]
    hd = [x for x in inv if u in str(x["Ten_NB"]).upper()]
    print("##", key, "| HDDT mua:", [(x["Nam"], x["So_HD"], round(float(x["GT_chua_thue"] or 0) + float(x["Thue_GTGT"] or 0))) for x in hd][:4], len(hd))
    for x in rows[:5]:
        if x["co"]:
            print("    Co331", x["gs"], x["ct"], "TKDU", x["tkdu"], f"{x['co']:,.0f}", x["dg"][:70])
    print("    dong so:", len(rows), "tong Co", f"{sum(x['co'] for x in rows):,.0f}")
