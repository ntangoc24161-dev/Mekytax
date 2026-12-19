import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wf=openpyxl.load_workbook(p,data_only=False); wv=openpyxl.load_workbook(p,data_only=True)
s='TINH PHAT + CHAM NOP (C T)'
f=wf[s]; v=wv[s]
print("dims",f.max_row,f.max_column)
for r in range(1,f.max_row+1):
    row=[]
    for c in range(1,min(f.max_column,14)+1):
        cf=f.cell(r,c).value; cv=v.cell(r,c).value
        if cf is None and cv is None: continue
        col=openpyxl.utils.get_column_letter(c)
        if isinstance(cf,str) and cf.startswith('='):
            row.append(f"{col}{r}={cf} -> {cv}")
        else:
            row.append(f"{col}{r}: {cf}")
    if row: print(" | ".join(row))
