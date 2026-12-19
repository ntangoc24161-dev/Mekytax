import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
SO=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
BAK=SO.replace('.xlsm','.bak-truoc-sua-stt-20261218.xlsm')
wb=openpyxl.load_workbook(SO,data_only=False,keep_vba=True)
wo=openpyxl.load_workbook(BAK,data_only=False,keep_vba=True)
ws=wb['02_DANG_THUC_HIEN']; wso=wo['02_DANG_THUC_HIEN']
n=0
for r in range(1,wso.max_row+1):
    cu=wso.cell(r,1).value; moi=ws.cell(r,1).value
    if cu!=moi:
        ws.cell(r,1).value=cu; n+=1
wb.save(SO)
print("đã hoàn nguyên",n,"ô ở 02_DANG_THUC_HIEN")
# kiem tra chung cuoc
wv=openpyxl.load_workbook(SO,data_only=False,keep_vba=True)
a=wv['01_DA_BAN_HANH']; b=wv['02_DANG_THUC_HIEN']
print("01 A20..A24:",[a.cell(r,1).value for r in range(20,25)])
print("02 A5..A8  :",[b.cell(r,1).value for r in range(5,9)])
