import sys, openpyxl
p, sh = sys.argv[1], sys.argv[2]
a, b = int(sys.argv[3]), int(sys.argv[4])
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb[sh]
wbf = openpyxl.load_workbook(p, data_only=False)
wsf = wbf[sh]
for r in range(a, b+1):
    vals = []
    for col in "ABCDEF":
        v = ws[f"{col}{r}"].value
        f = wsf[f"{col}{r}"].value
        if v not in (None, ""):
            tag = "=" if isinstance(f, str) and f.startswith("=") else "H"
            vals.append(f"{col}{r}[{tag}]={v}")
    if vals: print(" | ".join(vals))
