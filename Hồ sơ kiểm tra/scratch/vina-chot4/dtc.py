import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb=openpyxl.load_workbook(p); wd=openpyxl.load_workbook(p,data_only=True)
ws=wb["DTCHEP"]; wv=wd["DTCHEP"]
for r in list(range(296,320))+list(range(326,350)):
    lab=ws.cell(r,2).value or ws.cell(r,1).value
    row=[ws.cell(r,c).value for c in (3,4,5)]
    vals=[wv.cell(r,c).value for c in (3,4,5)]
    if lab or any(x is not None for x in row):
        print(r,"|",str(lab)[:45],"| C,D,E =",vals,"|",row)
