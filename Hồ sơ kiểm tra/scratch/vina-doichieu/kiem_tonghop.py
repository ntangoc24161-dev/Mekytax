import sys,zipfile; sys.stdout.reconfigure(encoding='utf-8')
from xml.etree import ElementTree as ET
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
z=zipfile.ZipFile(p); print("testzip:", z.testzip())
for n in ("word/settings.xml","word/_rels/settings.xml.rels","word/document.xml"):
    ET.fromstring(z.read(n)); print("parse OK:", n)
d=Document(p); print("doan:", len(d.paragraphs), "bang:", len(d.tables))
