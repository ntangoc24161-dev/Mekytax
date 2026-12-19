# -*- coding: utf-8 -*-
import io, openpyxl
P = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb = openpyxl.load_workbook(P)
ws = wb['BANG KE KO HOP LE  (2)']
ws.sheet_state = 'visible'
wb.save(P)
o = io.open("scratch/vina-bangke/kt.txt", "w", encoding="utf-8")
for r in range(4, 23):
    vals = []
    for c in range(1, 10):
        v = ws.cell(row=r, column=c).value
        if v is not None:
            vals.append("%s=%s" % (ws.cell(row=r, column=c).coordinate, v))
    if vals:
        o.write("r%d: %s\n" % (r, "  ".join(vals)))
o.write("\n-- sheet 1 r130-136 --\n")
w1 = wb['BANG KE KO HOP LE ']
for r in range(128, 137):
    vals = [("%s=%s" % (w1.cell(row=r, column=c).coordinate, w1.cell(row=r, column=c).value)) for c in range(1, 10) if w1.cell(row=r, column=c).value is not None]
    if vals: o.write("r%d: %s\n" % (r, "  ".join(vals)))
o.write("\n-- DTCHEP --\n")
d = wb['DTCHEP']
for ref in ('E305', 'E314', 'E316', 'E331', 'E335', 'E344', 'E346'):
    o.write("%s = %s\n" % (ref, d[ref].value))
o.write("\n-- TINH PHAT --\n")
t = wb['TINH PHAT + CHAM NOP (C T)']
for ref in ('C58', 'C60', 'C66', 'C67', 'G67', 'H67', 'I67', 'L67', 'B67', 'M67', 'N67', 'O67', 'P67', 'Q67'):
    o.write("%s = %s\n" % (ref, t[ref].value))
o.write("\nsheet_state: %s\n" % {n: wb[n].sheet_state for n in wb.sheetnames})
o.close()
print("OK")
