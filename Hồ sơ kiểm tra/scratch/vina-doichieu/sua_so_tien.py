import sys,shutil,os; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
bak=p.replace(".xlsm",".bak-truoc-sua-tien-vina-20261218.xlsm")
shutil.copy2(p,bak); print("sao luu:",os.path.basename(bak))
wb=openpyxl.load_workbook(p,keep_vba=True,data_only=False)
s=wb["01_DA_BAN_HANH"]
moi={"AN22":4400309,"AR22":763156,"AT22":1294162}
for k,v in moi.items():
    cu=s[k].value; s[k]=v; print(f"{k}: {cu} -> {v}")
wb.save(p); print("da luu")
wb2=openpyxl.load_workbook(p,keep_vba=True,data_only=False)
s2=wb2["01_DA_BAN_HANH"]
for k in moi: print("kiem lai",k,"=",s2[k].value)
for k in ("AP22","AS22","AV22","AW22","BA22","BD22"): print("  ct",k,"=",str(s2[k].value)[:40])
