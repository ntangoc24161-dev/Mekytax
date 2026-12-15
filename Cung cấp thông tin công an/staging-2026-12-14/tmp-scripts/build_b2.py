import json, re
rows = {int(k): v for k, v in json.load(open("live_rows_862_950.json", encoding="utf-8")).items()}
db = {}
with open("nnt_rows.tsv", encoding="utf-8") as f:
    for line in f:
        p = line.rstrip("\n").split("\t")
        if len(p) >= 12 and re.fullmatch(r"\d{10}", p[4].strip()):
            db.setdefault(p[4].strip(), p)
def dbinfo(m):
    h = db.get(m)
    if not h: return None
    return {"cqt": h[2], "to": h[9], "px": h[10], "name": h[5]}
# scope: 5 CV 07/12 by ledger rows (folder numbers)
scope = {
 "C46027/C46028 (CA TP HCM)": [887, 888],
 "2552/CAP-PCTP (CA Thuận Giao)": list(range(909, 915)),
 "13047/CSKT-Đ3 (CA Đồng Nai)": list(range(915, 942)),
 "677/PC03-Đ3 (CSKT CA Đồng Nai)": list(range(905, 909)),
 "1124/CQĐT-CSKT-Đ2 (CA Đồng Nai)": [903, 904],
}
print("TOTAL ROWS in scope:", sum(len(v) for v in scope.values()))
for cv, rs in scope.items():
    print("\n##", cv, "rows", rs[0], "-", rs[-1], "folder B:", rows[rs[0]][1])
    for r in rs:
        v = rows[r]
        m = v[9].strip()
        info = dbinfo(m)
        dbs = f"DB TCS3 {info['to']} ({info['px']})" if info else "không có trong DB NNT"
        print(f"  r{r} | MST {m} | {v[10][:45]} | TO={v[12]} | N={v[13]} | O={v[14]} | B={v[1]} | {dbs} | I={v[8]} | cboxCV={v[2][:25]} | hạn={v[17][:10]}")
