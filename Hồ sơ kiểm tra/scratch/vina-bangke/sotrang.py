import io
from docx import Document
from docx.text.paragraph import Paragraph
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P); o=io.open('sotrang.txt','w',encoding='utf-8'); n=0
for ch in d.element.body.iterchildren():
    if ch.tag.endswith('}p'):
        par=Paragraph(ch,d)
        if "gồm ...... trang" in par.text:
            for r in par.runs:
                if "gồm ...... trang" in r.text:
                    r.text=r.text.replace("gồm ...... trang","gồm 05 trang"); n+=1
                    o.write(r.text[:140]+"\n")
o.write("so run da sua: %d\n"%n)
if n: d.save(P); o.write("Da luu.\n")
o.close()
