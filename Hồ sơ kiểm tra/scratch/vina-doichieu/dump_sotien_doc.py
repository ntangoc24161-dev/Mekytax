import sys,re; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
cu=["4.992.352","810.401","1.412.571","7.062.857","1.336.588","9.812.016"]
units=["4.400.309","763.156","1.294.162","6.470.814","1.289.343","9.054.319"]
def loc():
    for i,par in enumerate(d.paragraphs): yield f"P{i}", par.text
    for ti,t in enumerate(d.tables):
        for ri,row in enumerate(t.rows):
            for ci,c in enumerate(row.cells): yield f"T{ti}r{ri}c{ci}", c.text
items=list(loc())
print("=== SO CU (can sua) ===")
for s in cu:
    hit=[k for k,txt in items if s in txt]
    print(f"{s}: {len(hit)} {hit[:12]}")
print("=== SO MOI (da dung dau) ===")
for s in units:
    hit=[k for k,txt in items if s in txt]
    print(f"{s}: {len(hit)} {hit[:8]}")
print("=== SO BANG CHU (co 'triệu') ===")
for k,txt in items:
    if "triệu" in txt.lower() or "nghìn đồng" in txt.lower():
        print(k, "|", txt.strip()[:200])
