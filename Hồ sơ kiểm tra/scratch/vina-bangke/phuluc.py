# -*- coding: utf-8 -*-
import io, copy
from docx import Document
from docx.shared import Pt, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.table import Table
from docx.text.paragraph import Paragraph

P=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
d=Document(P)
log=io.open('phuluc.txt','w',encoding='utf-8')

# --- 1. sua cau dan ---
i=0
for ch in d.element.body.iterchildren():
    if ch.tag.endswith('}p'):
        par=Paragraph(ch,d)
        if "có phụ lục đính kèm" in par.text:
            for r in par.runs:
                if "có phụ lục đính kèm" in r.text:
                    if i in (255,259):
                        r.text=r.text.replace("có phụ lục đính kèm","chi tiết Bảng kê hóa đơn không hợp lệ đính kèm")
                    else:
                        r.text=r.text.replace(", có phụ lục đính kèm","")
                    log.write("P%d da sua: %s\n"%(i,r.text[:120]))
        i+=1

# --- 2. dung phu luc ---
tbl18=d.tables[18]._tbl           # bang chu ky BBXN truong doan
tbl23=d.tables[23]._tbl           # bang chu ky BBKT (de chep)

def new_par(after, text, align=WD_ALIGN_PARAGRAPH.CENTER, bold=False, italic=False, size=13, brk=False):
    p=OxmlElement('w:p'); after.addnext(p)
    par=Paragraph(p,d)
    par.alignment=align
    par.paragraph_format.space_after=Pt(0)
    r=par.add_run()
    if brk: r.add_break(WD_BREAK.PAGE)
    r.text=text
    r.bold=bold; r.italic=italic
    r.font.size=Pt(size); r.font.name='Times New Roman'
    r._element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman')
    return p

cur=tbl18
cur=new_par(cur,"BẢNG KÊ HÓA ĐƠN KHÔNG HỢP LỆ",bold=True,size=13,brk=True)
cur=new_par(cur,"Chi phí quản lý doanh nghiệp, kèm thuế GTGT đầu vào tương ứng",italic=True,size=13)
cur=new_par(cur,"(Kèm theo Biên bản xác nhận số liệu ngày          tại CÔNG TY TNHH VINA MINH PHÁT)",italic=True,size=12)
cur=new_par(cur,"Đơn vị tính: Đồng",align=WD_ALIGN_PARAGRAPH.RIGHT,italic=True,size=12)

hdr=["STT","Số HĐ","Ngày HĐ","Tên người bán","MST","Mặt hàng","Giá trị chưa thuế","Thuế GTGT"]
rows=[
 ("Y","Năm 2024"),
 ("D",["1","5219","07/03/2024","CÔNG TY TNHH MỘT THÀNH VIÊN THƯƠNG MẠI DỊCH VỤ PHÚ THỊNH HƯNG","3701629659","Tủ lạnh","12.900.000","1.290.000"]),
 ("D",["2","20687","23/08/2024","CÔNG TY TNHH MỘT THÀNH VIÊN THƯƠNG MẠI DỊCH VỤ PHÚ THỊNH HƯNG","3701629659","Tủ mát Sanaky VH 168KL","5.627.273","562.727"]),
 ("C",["Cộng năm 2024","18.527.273","1.852.727"]),
 ("Y","Năm 2025"),
 ("D",["3","1884157","04/11/2025","CHI NHÁNH CÔNG TY CỔ PHẦN THẾ GIỚI DI ĐỘNG","0303217354-004","vivo Y04 (4-64GB) - Vàng Trắng","2.722.222","217.778"]),
 ("C",["Cộng năm 2025","2.722.222","217.778"]),
 ("C",["Tổng cộng","21.249.495","2.070.505"]),
]
t=d.add_table(rows=1+len(rows),cols=8)
t.style='Table Grid'
t.alignment=WD_TABLE_ALIGNMENT.CENTER
t.autofit=False
widths=[450,750,950,2350,1050,1650,1150,1010]

def setcell(c,text,bold=False,align=WD_ALIGN_PARAGRAPH.CENTER,size=11):
    c.text=""
    par=c.paragraphs[0]; par.alignment=align
    par.paragraph_format.space_after=Pt(0)
    r=par.add_run(text); r.bold=bold
    r.font.size=Pt(size); r.font.name='Times New Roman'
    r._element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman')

for j,h in enumerate(hdr):
    setcell(t.rows[0].cells[j],h,bold=True)
for k,(kind,val) in enumerate(rows):
    row=t.rows[k+1]
    if kind=="Y":
        row.cells[0].merge(row.cells[7])
        setcell(row.cells[0],val,bold=True,align=WD_ALIGN_PARAGRAPH.LEFT)
    elif kind=="D":
        for j,v in enumerate(val):
            al=WD_ALIGN_PARAGRAPH.LEFT if j in (3,5) else (WD_ALIGN_PARAGRAPH.RIGHT if j in (6,7) else WD_ALIGN_PARAGRAPH.CENTER)
            setcell(row.cells[j],v,align=al)
    else:
        row.cells[0].merge(row.cells[5])
        setcell(row.cells[0],val[0],bold=True,align=WD_ALIGN_PARAGRAPH.CENTER)
        setcell(row.cells[6],val[1],bold=True,align=WD_ALIGN_PARAGRAPH.RIGHT)
        setcell(row.cells[7],val[2],bold=True,align=WD_ALIGN_PARAGRAPH.RIGHT)

for row in t.rows:
    for j,c in enumerate(row.cells):
        if j<len(widths): c.width=Twips(widths[j])

cur.addnext(t._tbl); cur=t._tbl
cur=new_par(cur,"",size=12)
sig=copy.deepcopy(tbl23)
cur.addnext(sig)
log.write("Da chen bang ke 8 cot va khoi chu ky sau bang T18 (BBXN truong doan)\n")
d.save(P)
log.write("Da luu.\n")
log.close()
