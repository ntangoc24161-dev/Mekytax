import sys,zipfile; sys.stdout.reconfigure(encoding='utf-8')
from xml.etree import ElementTree as ET
from docx import Document
P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
z=zipfile.ZipFile(P); print("testzip:",z.testzip())
for n in ("word/settings.xml","word/_rels/settings.xml.rels","word/document.xml"): ET.fromstring(z.read(n))
print("parse XML OK")
d=Document(P); print("doan:",len(d.paragraphs),"bang:",len(d.tables))
items=[(f"P{i}",x.text) for i,x in enumerate(d.paragraphs)]
for ti,t in enumerate(d.tables):
    for ri,row in enumerate(t.rows):
        for ci,c in enumerate(row.cells): items.append((f"T{ti}r{ri}c{ci}",c.text))
print("=== dau vet vu TTP con sot ===")
for s in ["Thanh Thanh Phương","THANH THANH PHƯƠNG","3600840461","8327","Hoa Miên","158A/3","THANH LONG","VNPT","TÂM LIÊN PHÁT","ĐIỆN LỰC ĐỒNG NAI","SƠN ĐẠI MINH","2.016.401.476","năm 2020","2020 - 2025"]:
    h=[k for k,t in items if s in t]; print(f"  {s}: {len(h)} {h[:6]}")
print("=== thong tin Vina trong khoi xac minh ===")
for s in ["3602373999","Vina Minh Phát","G247","Bán buôn kim loại","Trần Như Văn","8229/QĐ-TCS3","Nguyễn Trần Thu Hà","3603548105","TRẤN BIÊN VN","3.853.637","Nguyễn Thị Lệ An","Nguyễn Trường Giang","TỔ KIỂM TRA SỐ 1","1161/QĐ-CT","108/2025/QH15","1873/TCT-TTKT"]:
    h=[k for k,t in items if s in t]; print(f"  {s}: {len(h)}")
print("=== cac van ban trong bo xac minh ===")
for k,t in items:
    tt=t.strip()
    if k.startswith("P") and int(k[1:])>=727 and any(m in tt for m in ("V/v: Cam kết","BIÊN BẢN LÀM VIỆC","TỜ TRÌNH LÃNH ĐẠO")) and len(tt)<90:
        print("  ",k,"|",tt)
