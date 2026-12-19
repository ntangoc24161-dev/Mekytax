import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wf=openpyxl.load_workbook(p,keep_vba=True,data_only=False)
wv=openpyxl.load_workbook(p,keep_vba=True,data_only=True)
sf=wf["01_DA_BAN_HANH"]; sv=wv["01_DA_BAN_HANH"]
hdr={}
for c in range(1,sf.max_column+1):
    h=sf.cell(5,c).value
    if h: hdr[c]=str(h).strip()
for c in range(1,sf.max_column+1):
    f=sf.cell(22,c).value; v=sv.cell(22,c).value
    if f is None and v is None: continue
    name=hdr.get(c,"")
    hit=any(k in name for k in ("Truy_thu","Cham_nop","Phat","Tong","phat_sinh","Tien","So_tien","Giam"))
    big=isinstance(v,(int,float)) and v and abs(v)>100000
    if hit or big:
        print(f"{sf.cell(22,c).coordinate:6s} {name:26s} ct={str(f)[:34]:36s} gt={v!r}")
