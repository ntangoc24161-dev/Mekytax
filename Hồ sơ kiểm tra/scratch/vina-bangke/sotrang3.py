import io
from docx import Document
from docx.text.paragraph import Paragraph
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P); o=io.open('sotrang3.txt','w',encoding='utf-8'); n=0
for ch in d.element.body.iterchildren():
    if ch.tag.endswith('}p'):
        par=Paragraph(ch,d)
        if "Biên bản được thông qua vào hồi" in par.text:
            for r in par.runs:
                if r.text=='......':
                    r.text='05'; n+=1
            o.write(par.text[:120]+"\n")
o.write("sua %d run\n"%n)
if n: d.save(P); o.write("Da luu.\n")
o.close()
