import sys, glob, xlrd, openpyxl
B = "G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/1. TD/15. THANH SEN_3603403068/2. HO SO NNT CUNG CAP/"
pats = sys.argv[1:]
for pat in pats:
    for f in glob.glob(B + pat):
        print("=====", f.split("/")[-1])
        if f.lower().endswith(".xls"):
            bk = xlrd.open_workbook(f)
            for sh in bk.sheets():
                print("-- sheet", sh.name, sh.nrows, sh.ncols)
                for r in range(min(sh.nrows, 25)):
                    row = [str(x)[:22] for x in sh.row_values(r) if x != ""]
                    if row: print(r+1, row)
        else:
            wb = openpyxl.load_workbook(f, data_only=True, read_only=True)
            for ws in wb.worksheets:
                print("-- sheet", ws.title, ws.max_row, ws.max_column)
                for i, row in enumerate(ws.iter_rows(values_only=True)):
                    if i >= 25: break
                    vals = [str(x)[:22] for x in row if x not in (None, "")]
                    if vals: print(i+1, vals)
