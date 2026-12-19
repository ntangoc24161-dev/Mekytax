import sys,shutil,os; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
bak=p.replace(".docx",".bak-truoc-sua-tien-20261218.docx")
shutil.copy2(p,bak); print("sao luu:",os.path.basename(bak))
THAY=[
 ("4.992.352","4.400.309"),
 ("810.401","763.156"),
 ("1.412.571","1.294.162"),
 ("7.062.857","6.470.814"),
 ("1.336.588","1.289.343"),
 ("9.812.016","9.054.319"),
 ("Một triệu bốn trăm mười hai nghìn năm trăm bảy mươi mốt đồng","Một triệu hai trăm chín mươi bốn nghìn một trăm sáu mươi hai đồng"),
 ("Bảy triệu không trăm sáu mươi hai nghìn tám trăm năm mươi bảy đồng","Sáu triệu bốn trăm bảy mươi nghìn tám trăm mười bốn đồng"),
 ("Chín triệu tám trăm mười hai nghìn không trăm mười sáu đồng","Chín triệu không trăm năm mươi bốn nghìn ba trăm mười chín đồng"),
]
d=Document(p)
# chi sua trong cac doan thuoc phan ho so ve, khong dung bang bien ban
dem={k:0 for k,_ in THAY}
gop=[]
def xu_ly(par, tag):
    txt=par.text
    can=[(a,b) for a,b in THAY if a in txt]
    if not can: return
    for a,b in can:
        xong=False
        for r in par.runs:
            if a in r.text:
                r.text=r.text.replace(a,b); dem[a]+=1; xong=True
        if not xong:
            # chuoi bi cat qua nhieu run -> gop ve run dau
            if par.runs:
                moi=par.text.replace(a,b)
                par.runs[0].text=moi
                for r in par.runs[1:]: r.text=""
                dem[a]+=1; gop.append((tag,a))
for i,par in enumerate(d.paragraphs): xu_ly(par, f"P{i}")
d.save(p); print("da luu")
print("--- so lan thay ---")
for k,_ in THAY: print(f"  {k}: {dem[k]}")
if gop: print("--- doan phai gop run ---"); [print("  ",t,a) for t,a in gop]
