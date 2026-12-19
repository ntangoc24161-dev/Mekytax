import sys; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
for ri,row in enumerate(d.tables[24].rows):
    print(ri,"||"," | ".join(c.text.strip().replace("\n"," ") for c in row.cells))
