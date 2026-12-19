# -*- coding: utf-8 -*-
import io, openpyxl
P = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb = openpyxl.load_workbook(P, data_only=True)
o = io.open("scratch/vina-bangke/gnt.txt", "w", encoding="utf-8")
for nm in ['GNT', 'GNT TNDN']:
    ws = wb[nm]
    o.write("=== %s dims=%s\n" % (nm, ws.dimensions))
    for r in range(1, min(ws.max_row, 80) + 1):
        vals = [("%s=%s" % (ws.cell(row=r, column=c).coordinate, ws.cell(row=r, column=c).value)) for c in range(1, 12) if ws.cell(row=r, column=c).value is not None]
        if vals: o.write("r%d: %s\n" % (r, "  ".join(vals)))
o.close()
print("OK")
