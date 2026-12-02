from collections import defaultdict
import build_kq22 as k
rows = k.load(k.K12, "IN09_Kho_GiaThanh")
so = {y: k.m.parse_so_cai(k.m.find_file(k.m.F21, y, "s03b"), y) for y in (2024, 2025)}
for y in (2024, 2025):
    a = so[y]["152"]
    d = [x for x in rows if int(x["Nam"]) == y]
    n = sum(x["Nhap_TT"] or 0 for x in d); xu = sum(x["Xuat_TT"] or 0 for x in d)
    print(y, "XNT nhap", f"{n:,.0f}", "| so 152 No", f"{a['cs'][0]:,.0f}", "| chenh", f"{n - a['cs'][0]:,.0f}")
    print(y, "XNT xuat", f"{xu:,.0f}", "| so 152 Co", f"{a['cs'][1]:,.0f}", "| chenh", f"{xu - a['cs'][1]:,.0f}")
    bad = [x for x in d if abs((x["Ton_DK_SL"] or 0) + (x["Nhap_SL"] or 0) - (x["Xuat_SL"] or 0) - (x["Ton_CK_SL"] or 0)) > 0.001
           or abs((x["Ton_DK_TT"] or 0) + (x["Nhap_TT"] or 0) - (x["Xuat_TT"] or 0) - (x["Ton_CK_TT"] or 0)) > 2]
    neg = [x for x in d if (x["Ton_CK_SL"] or 0) < -0.001 or (x["Ton_CK_TT"] or 0) < -1]
    odd = [x for x in d if abs(x["Ton_CK_SL"] or 0) < 0.001 and abs(x["Ton_CK_TT"] or 0) > 1000]
    odd2 = [x for x in d if (x["Ton_CK_SL"] or 0) > 0.001 and not (x["Ton_CK_TT"] or 0)]
    print(y, "dong", len(d), "| lech can doi", len(bad), "| ton am", len(neg), "| SL 0 con tien", len(odd), "| con SL gia tri 0", len(odd2))
def agg(y, q, v):
    o = defaultdict(lambda: [0.0, 0.0])
    for x in rows:
        if int(x["Nam"]) == y:
            o[str(x["Nhom_hang"]).split("|")[0].strip()][0] += x[q] or 0
            o[str(x["Nhom_hang"]).split("|")[0].strip()][1] += x[v] or 0
    return o
c, d = agg(2024, "Ton_CK_SL", "Ton_CK_TT"), agg(2025, "Ton_DK_SL", "Ton_DK_TT")
m = [(key, c.get(key, [0, 0]), d.get(key, [0, 0])) for key in set(c) | set(d)]
m = [t for t in m if abs(t[1][0] - t[2][0]) > 0.001 or abs(t[1][1] - t[2][1]) > 2]
print("ma hang cuoi 2024 khac dau 2025:", len(m), [(t[0], t[1], t[2]) for t in m[:4]])
