import io
from docx import Document
from docx.text.paragraph import Paragraph
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
o=io.open('runs.txt','w',encoding='utf-8')
i=0
for ch in d.element.body.iterchildren():
    if ch.tag.endswith('}p'):
        par=Paragraph(ch,d)
        if "có phụ lục đính kèm" in par.text:
            o.write("P%d runs=%d\n"%(i,len(par.runs)))
            for k,r in enumerate(par.runs):
                o.write("  r%d %r b=%s i=%s sz=%s\n"%(k,r.text,r.bold,r.italic,r.font.size))
        i+=1
o.close()
