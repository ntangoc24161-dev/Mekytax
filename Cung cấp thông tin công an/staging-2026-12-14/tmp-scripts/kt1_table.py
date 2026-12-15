import json, re
rows = {int(k): v for k, v in json.load(open("live_rows_862_950.json", encoding="utf-8")).items()}
db = {}
with open("nnt_rows.tsv", encoding="utf-8") as f:
    for line in f:
        p = line.rstrip("\n").split("\t")
        if len(p) >= 12 and re.fullmatch(r"\d{10}", p[4].strip()):
            db.setdefault(p[4].strip(), p)
for r in list(range(887,889))+list(range(909,915))+list(range(915,942))+list(range(905,909))+[903,904]:
    v = rows[r]
    if v[12].strip()=="KT1" and v[9].strip():
        h = db.get(v[9].strip())
        print(f"r{r}|{v[13] or '(chưa nhóm)'}|{v[9]}|{h[5] if h else v[10]}|{h[10] if h else '-'}|{v[14]}")
print("C46028 date cell D887:", repr(rows[887][3]), "| B887", rows[887][1], "| C887", rows[887][2][:60])
print("row887 col L:", rows[887][11][:70])
print("row 916 M,N,O:", rows[916][12], rows[916][13], rows[916][14])
