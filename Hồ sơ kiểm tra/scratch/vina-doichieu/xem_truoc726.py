import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P)
for i in range(700,727):
    t=d.paragraphs[i].text
    if t.strip(): print(f"P{i}: {t[:120]!r}")
print("--- runs P726 ---")
for j,r in enumerate(d.paragraphs[726].runs): print(j,repr(r.text))
