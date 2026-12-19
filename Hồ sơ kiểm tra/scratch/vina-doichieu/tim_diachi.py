import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
for i,par in enumerate(d.paragraphs):
    t=par.text.strip()
    if any(k in t for k in ("G247","Địa chỉ trụ sở","Ngành nghề","Trần Như Văn","Nguyễn Trần Thu Hà")):
        print(f"P{i}| {t[:150]}")
