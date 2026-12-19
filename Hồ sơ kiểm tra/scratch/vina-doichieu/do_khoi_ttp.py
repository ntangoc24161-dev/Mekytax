import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
import glob,os
base=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\18. THANH THANH PHUONG_3600840461"
for f in glob.glob(os.path.join(base,"**","TONG HOP*.docx"),recursive=True):
    print(f)
p=os.path.join(base,"0. BIEN BAN","TONG HOP.docx")
if not os.path.exists(p):
    for f in glob.glob(os.path.join(base,"**","*.docx"),recursive=True): print(" ?",f)
    sys.exit()
d=Document(p); print("doan:",len(d.paragraphs),"bang:",len(d.tables))
moc=["Cam kết doanh thu","BIÊN BẢN LÀM VIỆC","hỗ trợ cung cấp thông tin","TỜ TRÌNH","thu nhập cá nhân","xác minh"]
for i,par in enumerate(d.paragraphs):
    t=par.text.strip()
    if any(m.lower() in t.lower() for m in moc) and len(t)<160:
        print(f"P{i}| {t[:120]}")
