import sys, openpyxl
p, sh = sys.argv[1], sys.argv[2]
a, b = int(sys.argv[3]), int(sys.argv[4])
cols = sys.argv[5] if len(sys.argv)>5 else "ABCDEF"
wb = openpyxl.load_workbook(p, data_only=True); ws = wb[sh]
for r in range(a, b+1):
    vals=[]
    for col in cols:
        v = ws[f"{col}{r}"].value
        if v not in (None, ""): vals.append(f"{col}{r}={v}")
    if vals: print(" | ".join(vals))
