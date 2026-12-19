import openpyxl, io
base = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet"
out = io.open("scratch/vina-cks/out.txt","w",encoding="utf-8")
for y in ("2024","2025"):
    f = base + "\\" + y + "_So_chi_tiet_TK642.xlsx"
    wb = openpyxl.load_workbook(f, data_only=True)
    for ws in wb.worksheets:
        out.write("=== %s %s %s\n" % (y, ws.title, ws.max_row))
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            vals = [str(c) for c in row if c not in (None, "")]
            if vals:
                out.write("%d: %s\n" % (i, " | ".join(vals)))
out.close()
