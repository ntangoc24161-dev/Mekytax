import sys, openpyxl
targets = ["5219","20687","1884157"]
for path in sys.argv[1:]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            cells = ["" if c is None else str(c) for c in row]
            joined = "|".join(cells)
            for t in targets:
                if any(c.strip()==t or c.strip()==t+".0" for c in cells):
                    print(path.split("\\")[-1], ws.title, t)
                    print("   ", joined[:400])
                    break
    wb.close()
