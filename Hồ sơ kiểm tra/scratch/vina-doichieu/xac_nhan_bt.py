import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wv=openpyxl.load_workbook(p,data_only=True)
s=wv["TINH PHAT + CHAM NOP (C T)"]
for r in (57,62,67):
    row=[]
    for col in "BCHKMN":
        v=s[f"{col}{r}"].value
        row.append(f"{col}{r}={v!r}")
    print(" | ".join(row))
