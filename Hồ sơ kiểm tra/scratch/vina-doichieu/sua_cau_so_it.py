import sys,os,shutil,tempfile; sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
shutil.copy2(P,os.path.join(tempfile.gettempdir(),"TONG HOP VINA.bak-truoc-sua-cau.docx"))
THAY=[
 ("giai đoạn 2020 - 2025","giai đoạn 2024 - 2025"),
 ("hóa đơn đầu vào của các đơn vị sau:","hóa đơn đầu vào của đơn vị sau:"),
 ("Các đơn vị trên hiện không hoạt động tại địa chỉ đã đăng ký, tạm ngừng kinh doanh có thời hạn hoặc ngừng hoạt động nhưng chưa hoàn thành thủ tục chấm dứt hiệu lực mã số thuế.","Đơn vị trên hiện tạm ngừng kinh doanh có thời hạn."),
 ("hành vi của các đơn vị nêu trên","hành vi của đơn vị nêu trên"),
 ("nhận thấy các đơn vị sau đây có xuất hóa đơn","nhận thấy đơn vị sau đây có xuất hóa đơn"),
 ("hiện có trạng thái ngừng hoạt động chưa hoàn thành thủ tục chấm dứt hiệu lực mã số thuế, tạm ngừng kinh doanh hoặc không hoạt động tại địa chỉ đã đăng ký, chi tiết như sau:","hiện có trạng thái tạm ngừng kinh doanh có thời hạn, chi tiết như sau:"),
 ("tài liệu liên quan các đơn vị trên như sau:","tài liệu liên quan đơn vị trên như sau:"),
 ("- Tình trạng hoạt động kinh doanh của các công ty nêu trên","- Tình trạng hoạt động kinh doanh của công ty nêu trên"),
 ("- Tình hình kê khai, nộp thuế của các công ty nêu trên","- Tình hình kê khai, nộp thuế của công ty nêu trên"),
 ("đối với các đơn vị bán hàng cho","đối với đơn vị bán hàng cho"),
 ("có trạng thái ngừng hoạt động chưa hoàn thành thủ tục chấm dứt hiệu lực mã số thuế, tạm ngừng kinh doanh hoặc không hoạt động tại địa chỉ đã đăng ký:","có trạng thái tạm ngừng kinh doanh có thời hạn:"),
]
dem={a:0 for a,_ in THAY}
def thay_par(par):
    for a,b in THAY:
        while True:
            runs=par.runs
            if not runs: break
            full="".join(r.text for r in runs); k=full.find(a)
            if k<0: break
            pos=0; s_i=e_i=None; s_off=0
            for i,r in enumerate(runs):
                st,en=pos,pos+len(r.text)
                if s_i is None and en>k: s_i=i; s_off=k-st
                if en>=k+len(a): e_i=i; break
                pos=en
            if s_i is None or e_i is None: break
            if s_i==e_i: runs[s_i].text=runs[s_i].text.replace(a,b,1)
            else:
                dau=runs[s_i].text[:s_off]
                cuoi=runs[e_i].text[(k+len(a))-sum(len(x.text) for x in runs[:e_i]):]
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
for a,_ in THAY: print(f"  {dem[a]}x  {a[:62]}")
