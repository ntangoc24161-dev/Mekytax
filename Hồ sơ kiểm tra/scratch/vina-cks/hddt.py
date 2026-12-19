import openpyxl, io
f = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\1. DU LIEU THO NGANH THUE\1.2. Hoa don dien tu\HDDT_MUAVAO_CÔNG TY TNHH VINA MINH PHÁT.xlsx"
out = io.open("scratch/vina-cks/hddt.txt","w",encoding="utf-8")
wb = openpyxl.load_workbook(f, data_only=True)
for ws in wb.worksheets:
    out.write("=== %s rows=%s\n" % (ws.title, ws.max_row))
    for i,row in enumerate(ws.iter_rows(values_only=True),1):
        s = " | ".join(str(c) for c in row if c not in (None,""))
        if any(k in s.upper() for k in ("THC","VĨNH HY","VINH HY","PHÚ THỊNH HƯNG","THẾ GIỚI DI ĐỘNG")) or i<=12:
            out.write("%d: %s\n" % (i,s))
out.close()
