import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
for a,b in ((335,346),(410,420),(610,627)):
    print(f"########## P{a}-P{b} ##########")
    for i in range(a,b+1):
        t=d.paragraphs[i].text.strip()
        if t: print(f"P{i}| {t}")
    print()
