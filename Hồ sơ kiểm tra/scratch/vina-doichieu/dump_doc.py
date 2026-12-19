import sys,re; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
pat=re.compile(r'\d{1,3}(?:\.\d{3})+')
hits={}
def scan(txt,where):
    for m in pat.findall(txt):
        hits.setdefault(m,[]).append(where)
for i,par in enumerate(d.paragraphs):
    scan(par.text,f"P{i}")
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells):
            scan(c.text,f"T{ti}r{ri}c{ci}")
for k in sorted(hits,key=lambda x:-len(x)):
    print(k, len(hits[k]), hits[k][:6])
