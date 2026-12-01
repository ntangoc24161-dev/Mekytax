import openpyxl, json, re
import match_risk as mr
wb = openpyxl.load_workbook(mr.F_CV, read_only=True, data_only=True)
risk = json.load(open("risk.json", encoding="utf-8"))
want = set(risk["mua"]) | {mr.NNT}
for name, cols in (("F0", (1,)), ("F1", (1, 8))):
    ws = wb[name]
    n = 0; withm = 0; hit = {}
    for i, r in enumerate(ws.iter_rows(min_row=8, values_only=True)):
        if any(r):
            n += 1
        for c in cols:
            ms = mr.msts(r[c]) if c < len(r) else []
            withm += bool(ms) and c == cols[0]
            for m in ms:
                if m in want:
                    hit.setdefault((m, c), 0); hit[(m, c)] += 1
        if i < 2:
            print(name, "mau:", [str(x)[:18] for x in r[:9]])
    print(name, "dong co du lieu", n, "co MST ban", withm, "trung:", hit)
