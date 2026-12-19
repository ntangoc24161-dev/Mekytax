import sys; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
keys=["810.401","526.187","527.713","4.992.352","2.070.505","1.412.571","7.062.857","6.805","Ngay_bao_cao","Tong_cham_nop","cham_nop"]
def scan(txt,w):
    for k in keys:
        if k in txt: print(w,"|",k,"|",txt.strip().replace("\n"," ")[:120])
for i,par in enumerate(d.paragraphs): scan(par.text,f"P{i}")
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells): scan(c.text,f"T{ti}R{ri}C{ci}")
