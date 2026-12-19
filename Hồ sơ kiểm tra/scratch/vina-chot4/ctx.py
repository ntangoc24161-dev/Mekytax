import sys,re; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
body=d.element.body
# walk body in order, label paragraphs and tables
from docx.table import Table
from docx.text.paragraph import Paragraph
pi=0; ti=0
order=[]
for ch in body.iterchildren():
    tag=ch.tag.split('}')[1]
    if tag=="p":
        order.append(("P",pi,Paragraph(ch,d).text)); pi+=1
    elif tag=="tbl":
        order.append(("T",ti,"")); ti+=1
# print context around tables 29,30,32,33,42 and around P639,P649,P656,P665,P695,P717
idx={ (k,n):i for i,(k,n,_) in enumerate(order) }
for key in [("T",29),("T",30),("T",32),("T",33),("T",42),("P",649),("P",656),("P",665),("P",717)]:
    i=idx.get(key)
    print(f"===== {key[0]}{key[1]} =====")
    for j in range(max(0,i-6),min(len(order),i+3)):
        k,n,t=order[j]
        print(f"  {k}{n}: {t.strip()[:90]}")
