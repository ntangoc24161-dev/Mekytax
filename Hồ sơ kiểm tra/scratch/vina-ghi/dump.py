import sys, openpyxl
p, sh = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
ws = wb[sh]
for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row,200)):
    vals = [(c.coordinate, c.value) for c in r if c.value not in (None, "")]
    if vals: print(vals)
wb.close()
