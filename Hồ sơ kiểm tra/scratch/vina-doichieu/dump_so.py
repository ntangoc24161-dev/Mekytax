import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wf=openpyxl.load_workbook(p,data_only=False,keep_vba=True); wv=openpyxl.load_workbook(p,data_only=True,keep_vba=True)
f=wf['01_DA_BAN_HANH']; v=wv['01_DA_BAN_HANH']
hdr={}
for c in range(1,f.max_column+1):
    h=f.cell(1,c).value
    if h: hdr[c]=str(h)
print("max_row",f.max_row,"max_col",f.max_column)
# STT column find
for r in (21,22):
    print("="*20,"ROW",r)
    for c in range(1,f.max_column+1):
        cf=f.cell(r,c).value; cv=v.cell(r,c).value
        if cf is None and cv is None: continue
        col=openpyxl.utils.get_column_letter(c)
        print(f"  {col}{r} [{hdr.get(c,'')}] = {cf!r} -> {cv!r}")
