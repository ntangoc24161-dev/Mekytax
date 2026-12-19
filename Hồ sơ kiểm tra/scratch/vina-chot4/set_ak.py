import sys,shutil; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
d=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung"
p=d+r"\Danh sach kiem tra quyet toan pro.xlsm"
shutil.copy2(p,d+r"\Danh sach kiem tra quyet toan pro.bak-truoc-ngay-bao-cao-20261218.xlsm")
wb=openpyxl.load_workbook(p,keep_vba=True)
ws=wb["01_DA_BAN_HANH"]
print("truoc:",ws["AK22"].value,"| AH22:",ws["AH22"].value)
ws["AK22"]="=AJ22+1"
ws["AK22"].number_format=ws["AJ22"].number_format
wb.save(p)
wb2=openpyxl.load_workbook(p,keep_vba=True)
print("sau:",wb2["01_DA_BAN_HANH"]["AK22"].value)
