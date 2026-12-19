import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
BAK=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.bak-truoc-sua-stt-20261218.xlsm"
wf=openpyxl.load_workbook(BAK,data_only=False,keep_vba=True); wv=openpyxl.load_workbook(BAK,data_only=True,keep_vba=True)
f=wf['02_DANG_THUC_HIEN']; v=wv['02_DANG_THUC_HIEN']
for r in range(1,min(f.max_row,14)+1):
    print(r, repr(f.cell(r,1).value)[:40], '->', v.cell(r,1).value, '| D:', v.cell(r,4).value, '|', str(v.cell(r,5).value)[:28])
