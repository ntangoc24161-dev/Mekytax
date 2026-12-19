import io, sys
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
out=io.open('soi2.txt','w',encoding='utf-8')
body=d.element.body
ti=0; pi=0
for ch in body.iterchildren():
    tag=ch.tag.split('}')[1]
    if tag=='p':
        par=Paragraph(ch,d)
        t=par.text.strip()
        if t: out.write("P%d|%s\n"%(pi,t[:90]))
        pi+=1
    elif tag=='tbl':
        tb=Table(ch,d)
        out.write("### T%d rows=%d cols=%d | first=%s\n"%(ti,len(tb.rows),len(tb.columns),' / '.join(c.text.strip()[:18] for c in tb.rows[0].cells)))
        ti+=1
    elif tag=='sectPr':
        out.write("=== sectPr\n")
out.close()
