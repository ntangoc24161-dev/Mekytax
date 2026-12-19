import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
print("=== DOAN tu 727 ===")
for i in range(726,len(d.paragraphs)):
    t=d.paragraphs[i].text.strip()
    if t: print(f"P{i}| {t[:150]}")
print("\n=== BANG tu 45 ===")
for ti in range(45,len(d.tables)):
    t=d.tables[ti]
    print(f"--- BANG {ti}: {len(t.rows)}x{len(t.columns)}")
    for ri,row in enumerate(t.rows):
        print(f"   r{ri}: "+" || ".join(c.text.strip().replace("\n"," / ")[:50] for c in row.cells))
