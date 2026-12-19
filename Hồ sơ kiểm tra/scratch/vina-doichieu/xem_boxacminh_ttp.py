import sys; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\18. THANH THANH PHUONG_3600840461\0. BIEN BAN\TONG HOP.docx"
d=Document(p); body=d.element.body
# duyet theo thu tu body, danh so
seq=[]; pi=ti=0
for el in body.iterchildren():
    tg=el.tag.split('}')[-1]
    if tg=='p': seq.append(('p',pi,Paragraph(el,d))); pi+=1
    elif tg=='tbl': seq.append(('tbl',ti,Table(el,d))); ti+=1
    else: seq.append((tg,-1,None))
# tim chi so body cua P780
idx_p780=[k for k,(t,n,o) in enumerate(seq) if t=='p' and n==780][0]
print("body index cua P780 =",idx_p780,"| tong phan tu =",len(seq))
for k in range(idx_p780-2,len(seq)):
    t,n,o=seq[k]
    if t=='p':
        txt=o.text.strip()
        if txt: print(f"[{k}] P{n} | {txt[:110]}")
    elif t=='tbl':
        r0=" / ".join(c.text.strip()[:22] for c in o.rows[0].cells)
        print(f"[{k}] >>> BANG {n}: {len(o.rows)}x{len(o.columns)} | hang1: {r0[:120]}")
    else:
        print(f"[{k}] <{t}>")
