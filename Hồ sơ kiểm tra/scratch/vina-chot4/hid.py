import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb=openpyxl.load_workbook(p)
ws=wb["BANG KE KO HOP LE "]
vis=[r for r in range(12,136) if not ws.row_dimensions[r].hidden]
print("visible rows 12-135:",vis)
