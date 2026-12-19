import io, zipfile
from openpyxl import load_workbook
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
o=io.open('fix_so.txt','w',encoding='utf-8')
wb=load_workbook(P,data_only=False,keep_vba=True)
ws=wb['01_DA_BAN_HANH']
c=ws.cell(row=22,column=30)
o.write("truoc: %r\n"%c.value)
if isinstance(c.value,str) and c.value.strip()!=c.value:
    c.value=c.value.strip()
    wb.save(P)
    o.write("sau: %r -> da luu\n"%c.value)
z=zipfile.ZipFile(P)
o.write("vbaProject.bin: %d\n"%sum(1 for n in z.namelist() if n.endswith('vbaProject.bin')))
o.close()
