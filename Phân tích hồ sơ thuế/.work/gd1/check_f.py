import openpyxl
MST = "3603698904"
src = "src/"
wb = openpyxl.load_workbook(src + "CV_SoTheoDoi.xlsx", read_only=True, data_only=True)
print("CV sheets:", wb.sheetnames)
def scan(ws, cols, label):
    hits = []
    for r_i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        for c in cols:
            v = row[c] if c < len(row) else None
            if v is not None and MST in str(v).replace(" ", "").replace(".0", ""):
                hits.append((r_i, c, [x for x in row if x is not None][:8]))
    print(label, "hits:", len(hits))
    for h in hits[:6]:
        print("  ", h)
for name in wb.sheetnames:
    u = name.strip().upper()
    if u == "F0":
        scan(wb[name], range(0, 12), "F0 (any col)")
    if u == "F1":
        scan(wb[name], range(0, 12), "F1 (any col)")
wbc = openpyxl.load_workbook(src + "CA_Bao_cao_cong_van.xlsx", read_only=True, data_only=True)
print("CA sheets:", wbc.sheetnames)
for name in wbc.sheetnames:
    scan(wbc[name], range(0, 15), "CA " + name)
