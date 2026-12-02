"""Kiểm lại với quy tắc trạng thái đúng (loại mã 4, 6) và kiểm DT02, TN05, LD03 từ file gốc."""
import datetime as dt
import re
from collections import defaultdict
from xml.etree import ElementTree as ET
import verify as v
from verify import RAW, vn, q

mua, _ = v.portal("mua")
ban, _ = v.portal("ban")
bk, _ = v.bang_ke()
tk = v.returns()
ok = lambda x: x["tt"] not in ("4", "6")
new = lambda x: x["tt"] in ("1", "Hóa đơn mới")

print("== Kiem chung quy tac trang thai (ban ra, theo quy)")
for (y, qq), t in sorted(tk.items()):
    a = [x for x in ban if q(x["ngay"]) == (y, qq)]
    g1, t1 = sum(x["gt"] for x in a if new(x)), sum(x["thue"] for x in a if new(x))
    g2, t2 = sum(x["gt"] for x in a if ok(x)), sum(x["thue"] for x in a if ok(x))
    print(f"  Q{qq}/{y}: [34] {vn(t['ct34'])} | cach cu {vn(g1 - t['ct34'])} thue {vn(t1 - t['ct35'])} | cach moi {vn(g2 - t['ct34'])} thue {vn(t2 - t['ct35'])}")

key = lambda x: (x["mst"], x["so"])
valid = [x for x in mua if ok(x) and x["ngay"].year in (2024, 2025)]
bk_by = defaultdict(list)
for z in bk["mua"]:
    bk_by[key(z)].append(z)
hd_by = defaultdict(list)
for x in valid:
    hd_by[key(x)].append(x)

print("\n== GT04 / GT05 (mua vao) cach moi")
a4 = a5 = 0
for (y, qq), t in sorted(tk.items()):
    h = sum(x["gt"] for x in valid if q(x["ngay"]) == (y, qq))
    ht = sum(x["thue"] for x in valid if q(x["ngay"]) == (y, qq))
    a4 += abs(h - t["ct23"])
    a5 += abs(ht - t["ct24"])
    print(f"  Q{qq}/{y}: HDDT-[23] {vn(h - t['ct23'])} | thue HDDT-[24] {vn(ht - t['ct24'])}")
print("  tong tri tuyet doi: gia tri", vn(a4), "| thue", vn(a5))

print("\n== GT07 / GT08 / DQ07 cach moi")
only_bk = [z for z in bk["mua"] if key(z) not in hd_by]
cat = defaultdict(list)
for z in only_bk:
    excl = [x for x in mua if key(x) == key(z) and not ok(x)]
    same_mst = [x for x in valid if x["mst"] == z["mst"] and abs(x["gt"] - z["gt"]) < 2]
    same_so = [x for x in valid if x["so"] == z["so"] and abs(x["gt"] - z["gt"]) < 2]
    if excl:
        c = "HD da huy / da bi thay the (ma 4, 6)"
    elif any(x["ngay"] == z["ngay"] for x in same_mst):
        c = "co tren HDDT: cung MST, tien, ngay; so HD ghi khac"
    elif any(x["ngay"] == z["ngay"] for x in same_so):
        c = "co tren HDDT: cung so, tien, ngay; MST ghi khac"
    elif same_mst or same_so:
        c = "co HD cung tien nhung khac ngay (can xem)"
    else:
        c = "khong tim thay"
    cat[c].append(z)
for c, lst in sorted(cat.items(), key=lambda kv: -sum(abs(z["gt"]) for z in kv[1])):
    print(f"  {c}: {len(lst)} dong, {vn(sum(abs(z['gt']) for z in lst))}")
    if not c.startswith("co tren"):
        for z in sorted(lst, key=lambda z: -abs(z["gt"]))[:6]:
            print("       ", z["ngay"], z["so"], z["mst"], z["ten"][:34], vn(z["gt"]))
real = {c for c in cat if c in ("khong tim thay", "co HD cung tien nhung khac ngay (can xem)", "HD da huy / da bi thay the (ma 4, 6)")}
matched = {(z["ngay"], round(z["gt"])) for c, lst in cat.items() if c.startswith("co tren") for z in lst}
only_hd = [x for x in valid if key(x) not in bk_by and (x["ngay"], round(x["gt"])) not in matched]
print("  GT08 HDDT khong co tren bang ke:", len(only_hd), vn(sum(abs(x["gt"]) for x in only_hd)))
for x in sorted(only_hd, key=lambda x: -abs(x["gt"]))[:5]:
    print("       ", x["ngay"], x["so"], x["ten"][:40], vn(x["gt"]), "tt", x["tt"])
dq = []
for kind, port, lst in (("mua", mua, bk["mua"]), ("ban", ban, bk["ban"])):
    for z in lst:
        hits = [x for x in port if key(x) == key(z)]
        if hits and not any(ok(x) for x in hits):
            dq.append((kind, z))
print("  DQ07 dong bang ke tro toi HD ma 4/6:", len(dq), vn(sum(abs(z["gt"]) for _, z in dq)))

print("\n== HD01 / HD03 cach moi")
targets = ("0100110768024", "3600630513", "3601035228", "3603674068", "0102737963018")
extra = [z for c in real if c == "khong tim thay" for z in cat[c]]
num = sum(x["gt"] for x in valid if x["mst"] in targets)
den = sum(x["gt"] for x in valid) + sum(z["gt"] for z in extra)
print("  5 NCC", vn(num), "| tong mua", vn(den), "| ty trong", f"{num / den:.2%}", "| theo bang ke",
      f"{sum(z['gt'] for z in bk['mua'] if z['mst'] in targets) / sum(z['gt'] for z in bk['mua']):.2%}")
by = defaultdict(float)
for x in valid:
    by[x["mst"]] += x["gt"]
print("  Top-5:", f"{sum(sorted(by.values(), reverse=True)[:5]) / sum(by.values()):.2%}")

print("\n== DT02: ghep them theo ma gan giong")
import hd_match
table, dt_total, _ = hd_match.build()
for y in (2024, 2025):
    t = [r for r in table if r["nam"] == y]
    for r in t:
        r["k"] = hd_match.key(r["ma"])
    pairs = {2024: [(["HD12"], ["12HĐKTTS2021"])],
             2025: [(["042025HĐKTDHNSDTS"], ["042025KĐKTDHNSDTS"]), (["242024DHNĐLTS"], ["242024DHNGLTS", "242024DHMDLTS"]),
                    (["PL02704HĐKTTSIPL2023", "PL04704HĐKTTSIPL2023"], ["704HĐKTTSIPL2023"])]}[y]
    for a, b_ in pairs:
        d_ = sum(r["dt"] for r in t if r["k"] in a)
        g_ = sum(r["gv"] for r in t if r["k"] in b_)
        print(f"  {y} {a[0][:22]:22s} DT {vn(d_):>15} | {b_[0][:22]:22s} GV {vn(g_):>15} | GV/DT {g_ / d_ if d_ else 0:.0%}")
    paired = {k for a, b_ in pairs for k in a + b_}
    canon_done = set()
    rest = [r for r in t if r["dt"] and not r["gv"] and r["k"] not in paired]
    print("   doanh thu con lai khong co gia von (truoc khi gop ma rut gon):", [(r["ma"][:30], vn(r["dt"])) for r in rest])

print("\n== TN05 va LD03 (doc XML goc)")
tag = lambda e: e.tag.split("}")[-1]
for top, y, pat in (("1.", 2024, "BCTC 11320260415655721"), ("2.", 2025, "BCTC-01012025"), ("1.", 2025, "BCTC-01012025")):
    f = next(p for p in RAW.rglob("*.xml") if p.relative_to(RAW).parts[0].startswith(top) and pat in p.name)
    root = ET.parse(f).getroot()
    cd = {tag(x): float(x.text or 0) for s in root.iter() if tag(s) == "SoCuoiNam" for x in s}
    dtv = next(float(x.text) for s in root.iter() if tag(s) == "PL_KQHDSXKD" for p in s if tag(p) == "NamNay" for x in p if tag(x) == "ct01")
    print(f"  {y} ({'CQT' if top == '1.' else 'cong ty'}): ct140 {vn(cd.get('ct140', 0))} ct240 {vn(cd.get('ct240', 0))} DT {vn(dtv)} | (140+240)/DT {(cd.get('ct140', 0) + cd.get('ct240', 0)) / dtv:.2%}")
for f in RAW.rglob("*.xml"):
    if "TNCN 11320250303538755" not in f.name:
        continue
    root = ET.parse(f).getroot()
    for pl in root.iter():
        if tag(pl) == "PLuc_05_2_BK_QTT":
            det = [{tag(x): (x.text or "") for x in e.iter() if len(x) == 0} for e in pl.iter() if tag(e) == "BKeCTietCNhan"]
            det = [d for d in det if d.get("ct07")]
            cols = sorted({k for d in det for k, val in d.items() if k.startswith("ct") and val not in ("", "0")})
            amounts = [float(d["ct11"]) for d in det]
            print("  05-2 2024:", len(det), "nguoi | TNCT", vn(sum(amounts)), "| nho nhat", vn(min(amounts)), "| cac cot co so:", cols)
