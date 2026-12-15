import json, csv, re
rows = json.load(open("live_rows_862_950.json", encoding="utf-8"))
db = {}
with open("nnt_rows.tsv", encoding="utf-8") as f:
    for line in f:
        p = line.rstrip("\n").split("\t")
        if len(p) < 12: continue
        mst = p[4].strip()
        if re.fullmatch(r"\d{10}", mst) or re.fullmatch(r"\d{10}-\d{3}", mst):
            db.setdefault(mst, []).append(p)
mst_rows = {}
for r, v in rows.items():
    m = v[9].strip() if len(v) > 9 else ""
    if m and m not in ("",):
        mst_rows.setdefault(m, []).append((r, v[2], v[12], v[13], v[14]))
for m, lst in sorted(mst_rows.items(), key=lambda x: x[1][0][0]):
    hits = db.get(m, [])
    if hits:
        h = hits[0]
        info = f"DB: CQT={h[2]} | TO={h[9]} | CBQL={h[11]} | PX={h[10]} | QH={h[12]} | NAME={h[5][:40]}"
    else:
        info = "DB: KHONG CO"
    print(f"rows {[x[0] for x in lst]} MST {m} | sổ TO={lst[0][3]} | {info}")
