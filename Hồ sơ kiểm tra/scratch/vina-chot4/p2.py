import sys,re; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
for i in (216,217,218,219,220,221,222,254,255,256,310,311,312,318,319,320,321):
    print(f"--- P{i}: {d.paragraphs[i].text.strip()[:300]}")
print("=== count 'không tương ứng với doanh thu' per paragraph ===")
for i,par in enumerate(d.paragraphs):
    if "không tương ứng với doanh thu" in par.text: print("  P",i)
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells):
            if "không tương ứng với doanh thu" in c.text: print(f"  T{ti}R{ri}C{ci}")
