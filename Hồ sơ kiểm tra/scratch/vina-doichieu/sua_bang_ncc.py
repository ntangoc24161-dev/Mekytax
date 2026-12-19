import sys,os,shutil,tempfile; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
shutil.copy2(P,os.path.join(tempfile.gettempdir(),"TONG HOP VINA.bak-truoc-sua-bang-ncc.docx"))
MST="3603548105"; TEN="CÔNG TY CỔ PHẦN SẢN XUẤT THƯƠNG MẠI TRẤN BIÊN VN"
CQT="Đồng Nai-Thuế Đồng Nai"; TT="NNT tạm ngừng kinh doanh có thời hạn"; TIEN="3.853.637"

def dat(cell,txt):
    pars=cell.paragraphs
    p0=pars[0]
    if p0.runs:
        p0.runs[0].text=txt
        for r in p0.runs[1:]: r.text=""
    else:
        p0.add_run(txt)
    for p in pars[1:]:
        p._element.getparent().remove(p._element)

d=Document(P)
def xoa_hang(t,idxs):
    for i in sorted(idxs,reverse=True):
        el=t.rows[i]._element; el.getparent().remove(el)

# BANG 48 - bien ban lam viec (giu r0 header, r1 du lieu, r9 tong)
t=d.tables[48]
xoa_hang(t,range(2,9))
for col,val in ((0,"1"),(1,MST),(2,TEN),(3,TT),(4,TIEN)): dat(t.rows[1].cells[col],val)
dat(t.rows[2].cells[4],TIEN)
print("BANG 48 ->",len(t.rows),"hang")
# BANG 51 - cong van NCC
t=d.tables[51]
xoa_hang(t,range(2,9))
for col,val in ((0,"1"),(1,MST),(2,TEN),(3,CQT),(4,TT)): dat(t.rows[1].cells[col],val)
print("BANG 51 ->",len(t.rows),"hang")
# BANG 54 - to trinh NCC
t=d.tables[54]
xoa_hang(t,range(2,9))
for col,val in ((0,"1"),(1,MST),(2,TEN),(3,CQT)): dat(t.rows[1].cells[col],val)
print("BANG 54 ->",len(t.rows),"hang")
d.save(P); print("da luu")
d2=Document(P)
for ti in (48,51,54):
    tt=d2.tables[ti]; print(f"--- BANG {ti}: {len(tt.rows)}x{len(tt.columns)}")
    for ri,row in enumerate(tt.rows):
        print("   r%d: "%ri + " || ".join(c.text.strip()[:46] for c in row.cells))
