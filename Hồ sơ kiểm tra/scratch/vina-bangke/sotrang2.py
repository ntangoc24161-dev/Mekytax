import io
from docx import Document
from docx.text.paragraph import Paragraph
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P); o=io.open('sotrang2.txt','w',encoding='utf-8')
for ch in d.element.body.iterchildren():
    if ch.tag.endswith('}p'):
        par=Paragraph(ch,d)
        if "Biên bản được thông qua vào hồi" in par.text:
            o.write("PAR: %r\n"%par.text[:200])
            for k,r in enumerate(par.runs):
                o.write("  r%d %r\n"%(k,r.text))
o.close()
