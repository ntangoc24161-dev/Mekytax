import openpyxl, io, sys
f = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wv = openpyxl.load_workbook(f, data_only=True)
wf = openpyxl.load_workbook(f, data_only=False)
out = io.open("scratch/vina-chot/dump.txt","w",encoding="utf-8")
for name in ["DTCHEP","BANG KE KO HOP LE ","BANG KE KO HOP LE  (2)","TINH PHAT + CHAM NOP (C T)"]:
    wsv = wv[name]; wsf = wf[name]
    out.write("\n\n########## %s  rows=%s\n" % (name, wsv.max_row))
    maxc = min(wsv.max_column, 25)
    for r in range(1, wsv.max_row+1):
        cells=[]
        for c in range(1, maxc+1):
            v = wsv.cell(r,c).value
            fo = wsf.cell(r,c).value
            if v in (None,"") and fo in (None,""): continue
            col = wsv.cell(r,c).coordinate
            if isinstance(fo,str) and fo.startswith("="):
                cells.append("%s=[%s]{%s}" % (col, v, fo))
            else:
                cells.append("%s=%s" % (col, v))
        if cells:
            out.write("r%d: %s\n" % (r, "  ".join(cells)))
out.close()
