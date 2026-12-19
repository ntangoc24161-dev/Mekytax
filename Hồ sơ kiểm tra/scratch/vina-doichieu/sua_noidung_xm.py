import sys,os,shutil,tempfile; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
shutil.copy2(P,os.path.join(tempfile.gettempdir(),"TONG HOP VINA.bak-truoc-sua-noidung-xm.docx"))

THAY=[
 ("CÔNG TY TNHH THANH THANH PHƯƠNG","CÔNG TY TNHH VINA MINH PHÁT"),
 ("Công Ty TNHH Thanh Thanh Phương","Công ty TNHH Vina Minh Phát"),
 ("Công ty TNHH Thanh Thanh Phương","Công ty TNHH Vina Minh Phát"),
 ("3600840461","3602373999"),
 ("158A/3 Khu Phố 8B, Phường Long Bình, Thành phố Đồng Nai","G247, KP 7, Phường Long Bình, Thành phố Đồng Nai"),
 ("Bán buôn vật liệu, thiết bị lắp đặt khác trong xây dựng","Bán buôn kim loại và quặng kim loại"),
 ("Trần Thanh Phương","Trần Như Văn"),
 ("8327/QĐ-TCS3 ngày 12/12/2026","8229/QĐ-TCS3 ngày 11/12/2026"),
 ("từ năm 2020 đến năm 2025","từ năm 2024 đến năm 2025"),
 ("Nguyễn Thị Hoa Miên","Nguyễn Trần Thu Hà"),
 ("Chức vụ: Kiểm tra thuế","Chức vụ: Kiểm tra viên thuế"),
]
dem={a:0 for a,_ in THAY}

def thay_par(par):
    for a,b in THAY:
        while True:
            runs=par.runs
            if not runs: break
            full="".join(r.text for r in runs)
            k=full.find(a)
            if k<0: break
            # xac dinh dai run bi anh huong
            pos=0; s_i=e_i=None; s_off=0
            for i,r in enumerate(runs):
                st,en=pos,pos+len(r.text)
                if s_i is None and en>k: s_i=i; s_off=k-st
                if en>=k+len(a): e_i=i; break
                pos=en
            if s_i is None or e_i is None: break
            if s_i==e_i:
                runs[s_i].text=runs[s_i].text.replace(a,b,1)
            else:
                dau=runs[s_i].text[:s_off]
                cuoi_off=(k+len(a))-sum(len(x.text) for x in runs[:e_i])
                cuoi=runs[e_i].text[cuoi_off:]
                runs[s_i].text=dau+b
                for i in range(s_i+1,e_i): runs[i].text=""
                runs[e_i].text=cuoi
            dem[a]+=1

d=Document(P)
for i in range(727,len(d.paragraphs)): thay_par(d.paragraphs[i])
for ti in range(45,len(d.tables)):
    for row in d.tables[ti].rows:
        for c in row.cells:
            for par in c.paragraphs: thay_par(par)
d.save(P); print("da luu")
for a,_ in THAY: print(f"  {dem[a]:3d}x  {a[:58]}")
