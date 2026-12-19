import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p); body=d.element.body
seq=[]; pi=ti=0
for el in body.iterchildren():
    tg=el.tag.split('}')[-1]
    if tg=='p': seq.append(('p',pi)); pi+=1
    elif tg=='tbl': seq.append(('tbl',ti)); ti+=1
    else: seq.append((tg,-1))
print("tong phan tu body:",len(seq))
print("--- 8 phan tu cuoi ---")
for k in range(len(seq)-8,len(seq)):
    t,n=seq[k]
    if t=='p': print(f"[{k}] P{n} | {d.paragraphs[n].text.strip()[:80]!r}")
    elif t=='tbl': print(f"[{k}] BANG {n} {len(d.tables[n].rows)}x{len(d.tables[n].columns)}")
    else: print(f"[{k}] <{t}>")
print("--- dem sectPr trong body (ngat section) ---")
import re
xml=body.xml
print("so sectPr:", xml.count("<w:sectPr"))
print("--- dia chi / thong tin cty trong TONG HOP ---")
for i,par in enumerate(d.paragraphs[:60]):
    t=par.text.strip()
    if any(k in t for k in ("Địa chỉ","G247","Ngành nghề","Mã số thuế","Trần Như Văn")):
        print(f"P{i}| {t[:120]}")
