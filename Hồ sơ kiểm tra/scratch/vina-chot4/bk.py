import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
for do in (False,True):
    wb=openpyxl.load_workbook(p,data_only=do)
    for name in wb.sheetnames:
        if "BANG KE" in name.upper():
            ws=wb[name]
            print(f"=== [{name}] data_only={do} dims={ws.max_row}x{ws.max_column}")
            for r in range(1,min(ws.max_row,40)+1):
                vals=[ws.cell(r,c).value for c in range(1,min(ws.max_column,10)+1)]
                if any(v not in (None,"") for v in vals): print(" r%-3d"%r,vals)
