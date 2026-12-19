import sys; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
def scan(txt,where):
    for k in ("Hỏe","Hòe","Hoè"):
        if k in txt: print(where,"|",k,"|",txt.strip()[:90])
for i,par in enumerate(d.paragraphs): scan(par.text,f"P{i}")
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells):
            scan(c.text,f"T{ti}R{ri}C{ci}")
