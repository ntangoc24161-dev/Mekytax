import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\00. Theo doi chung\x"
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wf=openpyxl.load_workbook(p,data_only=False,keep_vba=True); wv=openpyxl.load_workbook(p,data_only=True,keep_vba=True)
for s in wf.sheetnames: print("SHEET:",repr(s))
f=wf['01_DA_BAN_HANH']; v=wv['01_DA_BAN_HANH']
for r in range(1,f.max_row+1):
    print(r, repr(f.cell(r,1).value), '->', v.cell(r,1).value, '| MST', v.cell(r,4).value, '|', str(v.cell(r,5).value)[:35])
