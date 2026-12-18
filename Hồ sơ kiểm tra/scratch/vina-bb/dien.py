import sys, copy
from docx import Document
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
XS='{http://www.w3.org/XML/1998/namespace}space'
path=sys.argv[1]
doc=Document(path)
body=doc.element.body

# map indices
paras={}; tbls={}
pi=ti=0
for ch in body.iterchildren():
    if ch.tag==W+'p': paras[pi]=ch; pi+=1
    elif ch.tag==W+'tbl': tbls[ti]=ch; ti+=1

def set_text(p, text):
    runs=[r for r in p.findall(W+'r')]
    if not runs:
        r=p.makeelement(W+'r',{}); p.append(r); runs=[r]
    first=runs[0]
    for r in runs[1:]: p.remove(r)
    for t in first.findall(W+'t'): first.remove(t)
    for tb in first.findall(W+'tab'): first.remove(tb)
    t=first.makeelement(W+'t',{}); t.text=text; t.set(XS,'preserve'); first.append(t)
    return p

def clone_after(p, text):
    np=copy.deepcopy(p); set_text(np,text); p.addnext(np); return np

def rows(tbl): return tbl.findall(W+'tr')
def cell_paras(tc): return tc.findall(W+'p')
def set_cell(tbl, r, c, text):
    tc=rows(tbl)[r].findall(W+'tc')[c]
    ps=cell_paras(tc)
    for extra in ps[1:]: tc.remove(extra)
    set_text(ps[0], text)
def del_row(tbl, r):
    tr=rows(tbl)[r]; tr.getparent().remove(tr)
def remove(el): el.getparent().remove(el)

def n(v):
    if v==0: return '0'
    s=f"{abs(v):,}".replace(',','.')
    return f"({s})" if v<0 else s

# ---------- numbers ----------
Q24_CP=38542421; Q24_KT=20015148; Q24_CL=-18527273
F24_CP=286000;   F24_KT=0;        F24_CL=-286000
T24_CP=23383942; T24_KT=42197215; T24_CL=18813273
X24_CP=4676788;  X24_KT=8439443;  X24_CL=3762655
G24=1852727
Q25_CP=21373734; Q25_KT=18651512; Q25_CL=-2722222
F25_CP=4511292;  F25_KT=0;        F25_CL=-4511292
T25_CP=19734769; T25_KT=26968283; T25_CL=7233514
X25_CP=3354911;  X25_KT=4584608;  X25_CL=1229697
G25=217778

CC24='Căn cứ Điều 4 Thông tư 96/2015/TT-BTC ngày 22/06/2015 của Bộ Tài chính.'
CC25='Căn cứ Điều 10 Nghị định số 320/2025/NĐ-CP ngày 15/12/2025 và Thông tư số 20/2026/TT-BTC ngày 12/03/2026.'
GT_HEAD='Giải trình số liệu chênh lệch qua kiểm tra:'

def s_qldn(v, cc):
    return f'*/ Chi phí quản lý doanh nghiệp giảm {n(abs(v))} đồng, do Công ty hạch toán chi phí không phục vụ hoạt động sản xuất kinh doanh, có phụ lục đính kèm. {cc}'
def s_gtgt(v, moc_truoc):
    cc=('Căn cứ theo khoản 10 Điều 1 Thông tư 26/2015/TT-BTC ngày 27/02/2015 của Bộ Tài chính.'
        if moc_truoc else 'Căn cứ theo Điều 26 Nghị định số 181/2025/NĐ-CP.')
    return (f'*/ Thuế giá trị gia tăng phải nộp tăng tương ứng là {n(v)} đồng, do Công ty hạch toán '
            f'các khoản chi không có đủ hóa đơn, chứng từ theo quy định. {cc}')
def s_cptc(v, cc):
    return f'*/ Chi phí tài chính giảm {n(abs(v))} đồng, do Công ty hạch toán chi phí không tương ứng với doanh thu. {cc}'

# ================= BBXN THANH VIEN (CPTC) =================
t=tbls[14]  # 2024
set_cell(t,1,1,'Chi phí tài chính'); set_cell(t,1,2,n(F24_CP)); set_cell(t,1,3,n(F24_KT)); set_cell(t,1,4,n(F24_CL))
set_text(paras[220], GT_HEAD); clone_after(paras[220], s_cptc(F24_CL, CC24))
t=tbls[15]  # 2025
set_cell(t,1,1,'Chi phí tài chính'); set_cell(t,1,2,n(F25_CP)); set_cell(t,1,3,n(F25_KT)); set_cell(t,1,4,n(F25_CL))
set_text(paras[222], GT_HEAD); clone_after(paras[222], s_cptc(F25_CL, CC25))
for el in (paras[215],tbls[12],paras[216],paras[217],tbls[13],paras[218]): remove(el)

# ================= BBXN TRUONG DOAN (CPQLDN) =================
set_text(paras[252],'Chi phí quản lý doanh nghiệp.')
t=tbls[20]  # 2024
del_row(t,2)
set_cell(t,1,0,'1'); set_cell(t,1,1,'Chi phí quản lý doanh nghiệp')
set_cell(t,1,2,n(Q24_CP)); set_cell(t,1,3,n(Q24_KT)); set_cell(t,1,4,n(Q24_CL))
set_text(paras[260], GT_HEAD)
p=set_text(paras[261], s_qldn(Q24_CL, CC24)); clone_after(p, s_gtgt(G24, True))
t=tbls[21]  # 2025
del_row(t,2)
set_cell(t,1,0,'1'); set_cell(t,1,1,'Chi phí quản lý doanh nghiệp')
set_cell(t,1,2,n(Q25_CP)); set_cell(t,1,3,n(Q25_KT)); set_cell(t,1,4,n(Q25_CL))
p=set_text(paras[263], GT_HEAD)
p=clone_after(p, s_qldn(Q25_CL, CC25)); clone_after(p, s_gtgt(G25, False))
for el in (paras[254],tbls[18],paras[255],paras[256],tbls[19],paras[257],paras[258]): remove(el)

# ================= BBKT =================
# -- 2024
t=tbls[26]
del_row(t,2)  # chi phi ban hang
data=[('1','Chi phí quản lý doanh nghiệp',Q24_CP,Q24_KT,Q24_CL),
      ('2','Chi phí tài chính',F24_CP,F24_KT,F24_CL),
      ('3','Thu nhập chịu thuế',T24_CP,T24_KT,T24_CL),
      ('4','Thuế suất thuế TNDN','20%','20%',''),
      ('5','Thuế TNDN từ hoạt động SXKD',X24_CP,X24_KT,X24_CL)]
for i,(stt,ten,a,b,c) in enumerate(data, start=1):
    set_cell(t,i,0,stt); set_cell(t,i,1,ten)
    for j,v in ((2,a),(3,b),(4,c)):
        set_cell(t,i,j, v if isinstance(v,str) else n(v))
set_text(paras[313], GT_HEAD)
set_text(paras[314], f'Công ty báo cáo thu nhập chịu thuế {n(T24_CP)} đồng, Đoàn kiểm tra xác định thu nhập chịu thuế {n(T24_KT)} đồng, tăng {n(T24_CL)} đồng, nguyên nhân:')
p=set_text(paras[315], s_qldn(Q24_CL, CC24))
p=clone_after(p, s_gtgt(G24, True))
p=clone_after(p, s_cptc(F24_CL, CC24))
set_text(paras[316], f'=>Thuế TNDN truy thu qua kiểm tra: {n(X24_CL)} đồng.')
set_text(paras[317], f'      Thuế GTGT truy thu qua kiểm tra: {n(G24)} đồng.')
# -- 2025
t=tbls[27]
del_row(t,4)  # loi nhuan ke toan truoc thue
del_row(t,2)  # chi phi ban hang
data=[('1','Chi phí quản lý doanh nghiệp',Q25_CP,Q25_KT,Q25_CL),
      ('2','Chi phí tài chính',F25_CP,F25_KT,F25_CL),
      ('3','Thu nhập chịu thuế',T25_CP,T25_KT,T25_CL),
      ('4','Thuế suất thuế TNDN','17%','17%',''),
      ('5','Thuế TNDN từ hoạt động SXKD',X25_CP,X25_KT,X25_CL)]
for i,(stt,ten,a,b,c) in enumerate(data, start=1):
    set_cell(t,i,0,stt); set_cell(t,i,1,ten)
    for j,v in ((2,a),(3,b),(4,c)):
        set_cell(t,i,j, v if isinstance(v,str) else n(v))
set_text(paras[319], GT_HEAD)
set_text(paras[320], f'Công ty báo cáo thu nhập chịu thuế {n(T25_CP)} đồng, Đoàn kiểm tra xác định thu nhập chịu thuế {n(T25_KT)} đồng, tăng {n(T25_CL)} đồng, nguyên nhân:')
p=set_text(paras[321], s_qldn(Q25_CL, CC25))
p=clone_after(p, s_gtgt(G25, False))
p=clone_after(p, s_cptc(F25_CL, CC25))
p=set_text(paras[322], f'=>Thuế TNDN truy thu qua kiểm tra: {n(X25_CL)} đồng.')
clone_after(p, f'      Thuế GTGT truy thu qua kiểm tra: {n(G25)} đồng.')
# xoa khoi 2022, 2023
for el in (paras[304],tbls[24],paras[305],paras[306],tbls[25],
           paras[307],paras[308],paras[309],paras[310],paras[311]): remove(el)

# ================= MUC III NSNN =================
t=tbls[28]
qhns={2024:(-83059239,4676788,3762655,50000000,-124619796),
      2025:(-124619796,3354911,1229697,50000000,-170035188)}
del_row(t,5); del_row(t,4)   # 2022, 2023
for i,year in enumerate((2024,2025), start=4):
    v=qhns[year]
    set_cell(t,i,1,str(year))
    for j,val in zip(range(2,7), v):
        set_cell(t,i,j,n(val))

doc.save(path)
print('DA GHI TONG HOP.docx')
