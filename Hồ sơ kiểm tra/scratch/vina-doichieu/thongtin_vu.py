import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wb=openpyxl.load_workbook(p,keep_vba=True,data_only=True)
wf=openpyxl.load_workbook(p,keep_vba=True,data_only=False)
s=wb["01_DA_BAN_HANH"]; sf=wf["01_DA_BAN_HANH"]
for c in range(1,s.max_column+1):
    h=sf.cell(5,c).value
    v=s.cell(22,c).value
    if v is None: v=sf.cell(22,c).value
    if h and v not in (None,""):
        print(f"{sf.cell(22,c).coordinate:5s} | {str(h)[:34]:36s} | {str(v)[:70]}")
