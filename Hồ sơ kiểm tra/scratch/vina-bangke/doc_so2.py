import io
from openpyxl import load_workbook
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wb=load_workbook(P,data_only=True,keep_vba=True)
ws=wb['01_DA_BAN_HANH']
hdr=[ws.cell(row=5,column=c).value for c in range(1,70)]
o=io.open('so2.txt','w',encoding='utf-8')
for c in range(1,70):
    h=hdr[c-1]; v=ws.cell(row=22,column=c).value
    if h is not None or v is not None:
        o.write("c%d | %s | %r\n"%(c,h,v))
o.close()
