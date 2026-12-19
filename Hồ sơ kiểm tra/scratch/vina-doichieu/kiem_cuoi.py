import sys,zipfile; sys.stdout.reconfigure(encoding='utf-8')
from xml.etree import ElementTree as ET
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
z=zipfile.ZipFile(p); print("testzip:",z.testzip())
for n in ("word/settings.xml","word/_rels/settings.xml.rels","word/document.xml"): ET.fromstring(z.read(n))
print("parse XML: OK")
d=Document(p); print("doan:",len(d.paragraphs),"bang:",len(d.tables))
items=[(f"P{i}",x.text) for i,x in enumerate(d.paragraphs)]
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells): items.append((f"T{ti}r{ri}c{ci}",c.text))
print("=== so CU con sot ===")
for s in ["4.992.352","810.401","1.412.571","7.062.857","1.336.588","9.812.016","mười hai nghìn năm trăm bảy mươi mốt","tám trăm mười hai nghìn"]:
    h=[k for k,t in items if s in t]; print(f"  {s}: {len(h)} {h[:6]}")
print("=== so MOI ===")
for s in ["4.400.309","763.156","1.294.162","6.470.814","1.289.343","9.054.319","2.070.505","526.187"]:
    h=[k for k,t in items if s in t]; print(f"  {s}: {len(h)} {h[:8]}")
print("=== bien ban 2025 giu nguyen ===")
for k in ("T23r5c0","T23r5c1","T23r5c2","T23r5c3","T23r5c4","T24r5c5","T24r5c6"):
    for kk,t in items:
        if kk==k: print(" ",k,"|",t.strip()[:60])
print("=== kiem cong ===")
print("  6.470.814 + 1.289.343 + 1.294.162 =", 6470814+1289343+1294162)
print("  4.400.309 + 2.070.505 =", 4400309+2070505, "| 526.187 + 763.156 =", 526187+763156)
