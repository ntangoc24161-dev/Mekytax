import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wb=openpyxl.load_workbook(p,keep_vba=True,data_only=False)
ws=wb["01_DA_BAN_HANH"]
print("dims",ws.max_row,ws.max_column)
hdr={}
for c in range(1,ws.max_column+1):
    v=ws.cell(4,c).value
    if v: hdr[c]=str(v).replace("\n"," ")[:60]
# find vina row
vr=None
for r in range(5,ws.max_row+1):
    for c in range(1,ws.max_column+1):
        if str(ws.cell(r,c).value).strip()=="3602373999":
            vr=r;break
    if vr:break
print("vina row",vr)
from openpyxl.utils import get_column_letter as L
for c,h in hdr.items():
    val=ws.cell(vr,c).value if vr else None
    print(f"{L(c)}({c})|{h}|{val!r}")
