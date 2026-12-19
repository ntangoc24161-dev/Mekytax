import sys,re; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p); pat=re.compile(r'\b\d{2}/\d{2}/20\d{2}\b')
hits={}
for i,par in enumerate(d.paragraphs):
    for m in pat.findall(par.text): hits.setdefault(m,[]).append(f"P{i}")
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells):
            for m in pat.findall(c.text): hits.setdefault(m,[]).append(f"T{ti}r{ri}c{ci}")
for k in sorted(hits): print(k, len(hits[k]), hits[k][:8])
