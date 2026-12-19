import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wf=openpyxl.load_workbook(p,keep_vba=True,data_only=False)
sf=wf["01_DA_BAN_HANH"]
for c in range(ci("AM"),ci("BA")+1):
    L=gl(c)
    print(f"{L:3s} hdr={str(sf.cell(5,c).value)[:30]:32s} r21={str(sf.cell(21,c).value)[:26]:28s} r22={str(sf.cell(22,c).value)[:26]}")
