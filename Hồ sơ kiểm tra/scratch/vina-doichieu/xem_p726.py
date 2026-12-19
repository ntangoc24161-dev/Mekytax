import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
from lxml import etree
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P)
x=etree.tostring(d.paragraphs[726]._p,pretty_print=True).decode()
print(x[:4000])
print("\n=== cac doan khac co so 88 hoac 90 doc lap ===")
for i,p in enumerate(d.paragraphs):
    t=p.text.strip()
    if t in ('88','90') or ('Ánh Ngọc 88' in t): print(i,repr(t))
