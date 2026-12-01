from collections import defaultdict
from pathlib import Path

exec(compile((Path(__file__).parent / "nk.py").read_text(encoding="utf-8").split("# ---- B. theo hóa đơn")[0], "nk", "exec"))
so = {y: k.m.parse_so_cai(k.m.find_file(F, y, "s03b"), y) for y in YEARS}
for y in YEARS:
    where = defaultdict(lambda: defaultdict(float))
    for acct, a in so[y].items():
        if str(acct).startswith(("13", "33", "11", "9")):
            continue
        for t in a["txn"]:
            if t["no"]:
                where[t["ct"]][str(acct)[:3]] += t["no"]
    lines = [r for r in pur if r["nam"] == y and r["ma"] in codes]
    agg = defaultdict(float)
    for r in lines:
        accts = "+".join(sorted(where.get(r["ct"], {}))) or "khong thay chung tu tren so cai"
        agg[(r["ct"][:2], accts)] += r["gt"] - r["gt_tra"] - r["ck"]
    print(y, "mua ma kho theo (loai CT, TK ghi No):")
    for key, v in sorted(agg.items(), key=lambda kv: -kv[1])[:14]:
        print("    ", key, f"{v:,.0f}")
    bad = {x["ma"] for x in items if x["nam"] == y}
    direct = [r for r in lines if r["ma"] in bad and "152" not in where.get(r["ct"], {})]
    print("   dong ma lech khong ghi 152:", len(direct), f"{sum(r['gt'] for r in direct):,.0f}",
          "| mix:", f"{sum(r['gt'] for r in lines if r['ma'] in bad and set(where.get(r['ct'], {})) > {'152'}):,.0f}")
    both = defaultdict(float)
    for r in lines:
        w = where.get(r["ct"], {})
        both["co152" if "152" in w else "khong152"] += r["gt"] - r["gt_tra"] - r["ck"]
    print("  ", {a: f"{b:,.0f}" for a, b in both.items()}, "| 152 No", f"{so[y]['152']['cs'][0]:,.0f}")
    cts = {r["ct"] for r in lines if "152" in where.get(r["ct"], {})}
    print("   No 152 cua cac chung tu mua:", f"{sum(where[c]['152'] for c in cts):,.0f}",
          "| No 152 tu chung tu khac:", f"{sum(w.get('152', 0) for c, w in where.items() if c not in cts):,.0f}")
