import sys,re,shutil,os; sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
base=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN"
src=os.path.join(base,"TONG HOP.docx")
bak=os.path.join(base,"TONG HOP.bak-truoc-sua-nguyen-nhan-cptc-20261218.docx")
if not os.path.exists(bak): shutil.copy2(src,bak)

def tnodes(p):
    return [t for t in p.iter(W+'t')
            if not any(a.tag==W+'instrText' for a in [])]

def replace_in_par(p, old, new):
    nodes=[t for t in p.iter(W+'t')]
    if not nodes: return 0
    full="".join(n.text or "" for n in nodes)
    if old not in full: return 0
    cnt=full.count(old)
    newfull=full.replace(old,new)
    nodes[0].text=newfull
    nodes[0].set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    for n in nodes[1:]: n.text=""
    return cnt

d=Document(src)
OLD="hạch toán chi phí không tương ứng với doanh thu"
NEW="hạch toán chi phí lãi không phục vụ hoạt động sản xuất kinh doanh"
n1=0
for par in d.paragraphs: n1+=replace_in_par(par._p,OLD,NEW)
for t in d.tables:
    for row in t.rows:
        for c in row.cells:
            for par in c.paragraphs: n1+=replace_in_par(par._p,OLD,NEW)
print("CPTC replaced:",n1)

# P160: bo cum cham cham thua truoc truong tron Ngay_cong_bo
n2=0
for par in d.paragraphs:
    xml=par._p.xml
    if "MERGEFIELD Ngay_cong_bo" in xml and "Hôm nay" in par.text:
        n2+=replace_in_par(par._p,"ngày ……  tháng …… năm 2026","ngày ")
        n2+=replace_in_par(par._p,"ngày …… tháng …… năm 2026","ngày ")
print("P160 date placeholder cleaned:",n2)
d.save(src)
print("saved")
