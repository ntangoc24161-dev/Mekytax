import sys,re; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
for i in (160,218,221,312,320):
    x=d.paragraphs[i]._p.xml
    seq=re.findall(r'<w:instrText[^>]*>(.*?)</w:instrText>|<w:t[^>]*>(.*?)</w:t>',x,re.S)
    print(f"--- P{i}: "+"".join([("{{"+a.strip()+"}}") if a else b for a,b in seq]))
