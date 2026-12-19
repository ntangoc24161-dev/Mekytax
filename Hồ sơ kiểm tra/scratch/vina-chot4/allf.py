import sys,re; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
def dump(el,where,txt):
    f=re.findall(r'MERGEFIELD *([A-Za-z0-9_]*)',el.xml)
    f=[x for x in f if x.startswith("Ngay")]
    if f or re.search(r"ngày\s*[….\.]{2,}",txt):
        print(f"{where} {f} :: {txt.strip()[:120]}")
for i,par in enumerate(d.paragraphs): dump(par._p,f"P{i}",par.text)
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells):
            for par in c.paragraphs: dump(par._p,f"T{ti}R{ri}C{ci}",par.text)
