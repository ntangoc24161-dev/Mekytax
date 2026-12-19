import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb=openpyxl.load_workbook(p,data_only=False)
print(wb.sheetnames)
ws=wb["QHNS 970"]
for r in range(1,min(ws.max_row,60)+1):
    vals=[ws.cell(r,c).value for c in range(1,10)]
    if any(v not in (None,"") for v in vals):
        print(r,vals)
