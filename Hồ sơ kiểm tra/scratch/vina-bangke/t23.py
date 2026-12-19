import io
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
t=d.tables[23]
o=io.open('t23.txt','w',encoding='utf-8')
for i,r in enumerate(t.rows):
    for j,c in enumerate(r.cells):
        o.write("R%dC%d: %s\n"%(i,j,repr(c.text)))
o.write("--- tblPr ---\n"+t._tbl.tblPr.xml[:1200])
o.close()
