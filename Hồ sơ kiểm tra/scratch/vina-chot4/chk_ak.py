import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wb=openpyxl.load_workbook(p,keep_vba=True)
ws=wb["01_DA_BAN_HANH"]
for r in range(5,35):
    if ws.cell(r,4).value:
        print(r,ws.cell(r,5).value,"| AH:",ws.cell(r,34).value,"| AJ:",ws.cell(r,36).value,"| AK:",ws.cell(r,37).value)
