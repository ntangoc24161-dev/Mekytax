import sys,os,shutil,copy,tempfile; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
SRC=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\18. THANH THANH PHUONG_3600840461\0. BIEN BAN\TONG HOP.docx"
DST=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
tmp=tempfile.gettempdir()
bak=os.path.join(tmp,"TONG HOP VINA.bak-truoc-ghep-xacminh-20261218.docx")
shutil.copy2(DST,bak); print("sao luu ra tam:",bak)

ds=Document(SRC); src_body=ds.element.body
src_els=list(src_body.iterchildren())
KHOI=src_els[840:937]           # bang 57 .. doan cuoi truoc sectPr
print("so phan tu copy:",len(KHOI), "| dau:",KHOI[0].tag.split('}')[-1], "| cuoi:",KHOI[-1].tag.split('}')[-1])

dd=Document(DST); body=dd.element.body
sect=body.find(W+'sectPr')
assert sect is not None, "khong thay sectPr cuoi"
# ngat section o cuoi phan hien co: nhan ban sectPr vao pPr doan cuoi
ps=[el for el in body.iterchildren() if el.tag==W+'p']
last=ps[-1]
pPr=last.find(W+'pPr')
if pPr is None:
    pPr=last.makeelement(W+'pPr',{}); last.insert(0,pPr)
if pPr.find(W+'sectPr') is None:
    pPr.append(copy.deepcopy(sect)); print("da ngat section o doan cuoi")

them=0
for el in KHOI:
    moi=copy.deepcopy(el)
    for sp in moi.findall('.//'+W+'sectPr'): sp.getparent().remove(sp)
    for ref in moi.findall('.//'+W+'headerReference')+moi.findall('.//'+W+'footerReference'):
        ref.getparent().remove(ref)
    sect.addprevious(moi); them+=1
print("da them",them,"phan tu truoc sectPr cuoi")
dd.save(DST); print("da luu")
d2=Document(DST); print("sau ghep -> doan:",len(d2.paragraphs),"bang:",len(d2.tables))
