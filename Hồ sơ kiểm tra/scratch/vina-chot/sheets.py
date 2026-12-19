import openpyxl, io
f = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb = openpyxl.load_workbook(f, data_only=False)
out = io.open("scratch/vina-chot/sheets.txt","w",encoding="utf-8")
for ws in wb.worksheets:
    out.write("%-35s dims=%s max_row=%s max_col=%s state=%s\n" % (ws.title, ws.dimensions, ws.max_row, ws.max_column, ws.sheet_state))
out.close()
