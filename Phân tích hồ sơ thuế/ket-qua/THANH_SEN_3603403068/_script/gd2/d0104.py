import build_kq22 as k
m = k.m.parse_so_cai(k.m.find_file(k.m.F21, 2024, "s03b"), 2024)
for t in m["152"]["txn"]:
    if t["ct"] in ("NK00035", "NK00036", "NK00037", "NK00041") and t["no"] > 8e7:
        print(t["ct"], "ghi so", t["gs"], "ngay CT", t["dct"], f"{t['no']:,.0f}", t["tkdu"], t["dg"][:70])
t = [x for x in m["152"]["txn"] if str(x["gs"]) == "2024-04-01" and x["no"]]
print("No 152 ngay 01/04/2024:", len(t), f"{sum(x['no'] for x in t):,.0f}", sorted({x['ct'] for x in t})[:12])
c = [x for x in m["152"]["txn"] if x["co"] and "2024-04-01" <= str(x["gs"]) <= "2024-04-30"]
print("Co 152 thang 4/2024:", f"{sum(x['co'] for x in c):,.0f}")
