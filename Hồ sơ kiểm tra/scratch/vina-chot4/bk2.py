import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb=openpyxl.load_workbook(p)
for name in ("BANG KE KO HOP LE ","BANG KE KO HOP LE  (2)"):
    ws=wb[name]
    print(f"=== [{name}] max_row={ws.max_row}")
    print("merges:",[str(m) for m in ws.merged_cells.ranges][:40])
    for r in range(1,ws.max_row+1):
        vals=[ws.cell(r,c).value for c in range(1,11)]
        if any(v not in (None,"") for v in vals): print(" r%-4d"%r,vals)
