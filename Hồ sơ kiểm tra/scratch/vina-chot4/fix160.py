import sys,re; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(p)
par=d.paragraphs[160]._p
nodes=[t for t in par.iter(W+'t')]
for i,n in enumerate(nodes): print(i,repr(n.text))
# nut cuoi cung nam sau truong tron -> tra dau ; ve do
nodes[0].text="Hôm nay, hồi 8 giờ 00 ngày "
nodes[0].set('{http://www.w3.org/XML/1998/namespace}space','preserve')
nodes[-1].text=";"
seq=re.findall(r'<w:instrText[^>]*>(.*?)</w:instrText>|<w:t[^>]*>(.*?)</w:t>',par.xml,re.S)
print("AFTER: "+"".join([("{{"+a.strip()+"}}") if a else b for a,b in seq]))
d.save(p)
