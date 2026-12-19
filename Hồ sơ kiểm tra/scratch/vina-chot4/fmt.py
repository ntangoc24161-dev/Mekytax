import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb=openpyxl.load_workbook(p)
ws=wb["BANG KE KO HOP LE "]
for r in (12,13,20,50,100,131,132):
    c=ws.cell(r,7)
    b=c.border
    print(r,"border L/R/T/B:",b.left.style,b.right.style,b.top.style,b.bottom.style,"| h:",ws.row_dimensions[r].height,"| hidden:",ws.row_dimensions[r].hidden)
print("print_area:",ws.print_area)
ws2=wb["BANG KE KO HOP LE  (2)"]
print("(2) print_area:",ws2.print_area, "max_row",ws2.max_row)
for r in (13,19,20,23):
    b=ws2.cell(r,7).border
    print("(2)",r,b.left.style,b.right.style,b.top.style,b.bottom.style)
