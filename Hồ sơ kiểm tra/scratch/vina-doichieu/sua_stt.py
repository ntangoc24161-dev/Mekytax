import sys,shutil,datetime; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
SO=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
BAK=SO.replace('.xlsm','.bak-truoc-sua-stt-20261218.xlsm')
shutil.copy2(SO,BAK); print("sao lưu:",BAK)
wb=openpyxl.load_workbook(SO,data_only=False,keep_vba=True)
for sheet in ('01_DA_BAN_HANH','02_DANG_THUC_HIEN'):
    ws=wb[sheet]; sua=[]
    for r in range(6,ws.max_row+1):
        c=ws.cell(r,1); v=c.value
        if isinstance(v,str) and v.startswith('=IF(D') and 'ROW()-4' in v:
            moi=f'=IF(D{r}<>"",ROW()-5,"")'
            sua.append((r,v,moi)); c.value=moi
    print(sheet,"sửa",len(sua),"ô:",[r for r,_,_ in sua])
wb.save(SO)
# kiem tra lai
wb2=openpyxl.load_workbook(SO,data_only=False,keep_vba=True)
ws=wb2['01_DA_BAN_HANH']
for r in range(20,25):
    print(" A%d"%r, ws.cell(r,1).value, "| MST", ws.cell(r,4).value, "|", str(ws.cell(r,5).value)[:30])
