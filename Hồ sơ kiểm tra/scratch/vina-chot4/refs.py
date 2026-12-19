import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb=openpyxl.load_workbook(p)
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            v=c.value
            if isinstance(v,str) and v.startswith("=") and "BANG KE" in v.upper():
                print(f"{ws.title}!{c.coordinate} = {v}")
