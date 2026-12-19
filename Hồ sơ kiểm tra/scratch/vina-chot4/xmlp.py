import sys,re; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
ns='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
for i in (160,206,243,285,358,367,514,524,564,695,717):
    par=d.paragraphs[i]
    x=par._p.xml
    f=re.findall(r'MERGEFIELD *([A-Za-z0-9_]*)',x)
    print(f"P{i} fields={f}")
    print("   text:",par.text.strip()[:150])
