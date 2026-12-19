import sys; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.utils import get_column_letter as L
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wb=openpyxl.load_workbook(p,keep_vba=True,data_only=False)
ws=wb["01_DA_BAN_HANH"]
for c in range(1,ws.max_column+1):
    hs=[str(ws.cell(r,c).value).replace("\n"," ") for r in (3,4,5) if ws.cell(r,c).value is not None]
    print(f"{L(c)}({c}) :: {' / '.join(hs)[:70]} :: {ws.cell(22,c).value!r}")
