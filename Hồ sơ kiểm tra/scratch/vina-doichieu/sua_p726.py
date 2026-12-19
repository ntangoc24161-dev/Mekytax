import sys,os,shutil,tempfile; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
bak=os.path.join(tempfile.gettempdir(),"TONG HOP VINA.bak-truoc-sua-p726.docx")
shutil.copy2(P,bak); print("backup:",bak)
d=Document(P); p=d.paragraphs[726]; rs=p.runs
assert rs[2].text==' 88' and rs[11].text=='90', [r.text for r in rs]
rs[2].text=''
for idx in (11,10):
    rs[idx]._r.getparent().remove(rs[idx]._r)
d.save(P)
d2=Document(P); print("sau sua P726:",repr(d2.paragraphs[726].text))
print("doan:",len(d2.paragraphs),"bang:",len(d2.tables))
