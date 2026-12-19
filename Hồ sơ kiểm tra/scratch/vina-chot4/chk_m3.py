import sys; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
for ti,t in enumerate(d.tables):
    head=" | ".join(c.text.strip().replace("\n"," ")[:25] for c in t.rows[0].cells)[:140]
    print(f"--T{ti} rows={len(t.rows)} :: {head}")
