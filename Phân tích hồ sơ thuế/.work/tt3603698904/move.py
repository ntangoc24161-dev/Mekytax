import os, sys, json, csv, hashlib, collections
B="G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/Dang kiem tra/KE HOACH/PHUC_NGUYEN_TIEN_3603698904"
BS=chr(92)
def lp(r): return BS*2+'?'+BS+os.path.abspath(B+'/'+r)
R=json.load(open('inventory.json',encoding='utf-8'))
md={r['rel']:r['md5'] for r in R}
A='1. DU LIEU THO NGANH THUE/'; H='2. HO SO NNT CUNG CAP/'; Q='3. DU LIEU BO SUNG & TRA CUU QLT/'; K='4. KET QUA PHAN TICH/'
X=A+'1.1. To khai XML/'; N=A+'1.3. Nghia vu nop thue & Thong bao/'
S1=H+'2.1. So ke toan tong hop va chi tiet/'; S3=H+'2.3. Ngan hang & Dong tien/'; S4=H+'2.4. Lao dong - Tien luong - TSCD/'; S5=H+'2.5. Bang ke mua vao ban ra/'
CXN=Q+'3.4. Giai trinh & Ho so bo sung/CHO XAC NHAN/'
DUP=K+'sao-luu/trung/'; OLD=K+'sao-luu/ban-cu/'
moves={}   # src -> (dst, ly do)
def mv(s,d,why):
    assert s in md,s; assert s not in moves,s; moves[s]=(d,why)
def dup(s,why='trung md5'): mv(s,DUP+s,why)

C=H+'cty gui/NĂM 2025/'
for src,dst in [('TK 1111.xlsx',S1+'2025_TK 1111.xlsx'),('Tk 1331.xlsx',S1+'2025_TK 1331.xlsx'),
 ('So_nhat_ky_chung.xlsx',S1+'2025_So_nhat_ky_chung.xlsx'),('Chi_tiet_cong_no_phai_thu.xlsx',S1+'2025_Chi_tiet_cong_no_phai_thu.xlsx'),
 ('Chi_tiet_cong_no_phai_tra.xlsx',S1+'2025_Chi_tiet_cong_no_phai_tra.xlsx'),('TK 1221.xlsx',S3+'2025_TK 1121.xlsx'),
 ('So_tien_gui_ngan_hang.xlsx',S3+'2025_So_tien_gui_ngan_hang.xlsx'),('BẢNG LƯƠNG 2025 - PHUC NGUYEN TIEN.xlsx',S4+'2025_BẢNG LƯƠNG 2025.xlsx'),
 ('Bảng kê mua vào.xlsx',S5+'2025_Bảng kê mua vào 2025.xlsx'),('Bảng kê bán ra.xlsx',S5+'2025_Bảng kê bán ra 2025.xlsx')]:
    mv(C+src,dst,'ho so 2025 chua phan loai')
mv(S1+'2020_Bảng tính khấu hao TSCĐ.xlsx',S4+'2020_Bảng tính khấu hao TSCĐ.xlsx','khau hao TSCD')
mv(S1+'danh sách lọc lại.xlsx',Q+'3.4. Giai trinh & Ho so bo sung/danh sách lọc lại.xlsx','danh sach HD can giai trinh')
mv(S1+'BCTC   bo sung .xls',X+'Thuyet_minh_BCTC_2020_bo_sung.xls','thuyet minh BCTC 2020')
mv(S1+'BCTC   bo sung .xlsx',X+'Thuyet_minh_BCTC_2020_bo_sung.xlsx','thuyet minh BCTC 2020')
for s,dst in [(S1+'BCTC   bo sung',X+'BCTC 2020 bo sung.xml'),(S1+'TB01   bo sung',N+'TB01 phat hanh hoa don 2020.xml')]:
    same=[p for p in md if md[p]==md[s] and p!=s]
    print('XML khong duoi',s,'| ban sao:',same)
    if any(p.startswith(X) for p in same): dup(s,'XML trung voi ban trong 1.1')
    else:
        mv(s,dst,'XML thieu duoi .xml')
        for p in same: dup(p)
mv(X+'ToKhai_04/SS-HĐĐT.xml',N+'04_SS-HDDT_2026-03-11.xml','thong bao HD sai sot, khong phai to khai')
mv(A+'1.2. Hoa don dien tu/HDDT BAN RA TAM THIEN NI 2023.xlsx',CXN+'HDDT BAN RA TAM THIEN NI 2023.xlsx','HD cua DN khac (Tam Thien Nhi)')
mv(S1+'Lich su cty Tam Thien Ni.XLSX',CXN+'Lich su cty Tam Thien Ni.XLSX','du lieu DN khac')
mv(S5+'TH HD MV.xlsx',CXN+'TH HD MV.xlsx','file lam viec, khong ro nguoi lap')
mv(S5+'Bang_ke_mua_vao_ban_ra_tong_hop_2020-2025.xlsx',OLD+'tu-2.5/Bang_ke_mua_vao_ban_ra_tong_hop_2020-2025.xlsx','san pham phan tich, khong phai bang ke DN')

# 1.1: trung y het -> giu ten mo ta
g=collections.defaultdict(list)
for p in md:
    if p.startswith(X) and p not in moves: g[md[p]].append(p)
for v in g.values():
    if len(v)>1:
        v.sort(key=lambda p:(os.path.basename(p).startswith('TO_KHAI'),'(1)' in p,len(p),p))
        for p in v[1:]: dup(p,'trung voi '+os.path.basename(v[0]))
dup(A+'1.4. Tong hop danh sach NLD theo QTT TNCN/Tong_hop_danh_sach_NLD_theo_QTT_TNCN.xlsx')
for p in list(md):
    if p.startswith(Q+'3.3.') and any(md[q]==md[p] and q.startswith(A+'1.4.') for q in md): dup(p,'trung voi 1.4')
# folder khong chuan
for p in md:
    if p in moves: continue
    if p.startswith(A+'1.2. Hoa don dien tu & Bang ke/') or p.startswith(H+'cty gui/'): dup(p)
for p in [K+f for f in ['Bang_ke_mua_vao_ban_ra_tong_hop_2020-2025.xlsx','Tong_hop_doi_chieu_GTGT_TNDN_3603698904.xlsx','Tong_hop_NCC_mua_vao_CV_trang_thai.xlsx','Phan_tich_ho_so_cong_ty_PHUC_NGUYEN_TIEN_3603698904.xlsx','KQ1_3603698904.xlsx']]:
    if any(md[q]==md[p] and q.startswith(K+'cau-thanh/') for q in md): dup(p,'trung voi cau-thanh')
    else: mv(p,OLD+p[len(K):],'ket qua ban cu')
for p in md:
    if p.startswith('ket-qua/') or p.startswith('7. Sao luu tong hop/'):
        if any(md[q]==md[p] and q.startswith(K+'cau-thanh/') for q in md): dup(p,'trung voi cau-thanh')
        else: mv(p,OLD+p,'ket qua ban cu')

# kiem tra an toan: moi file vao 'trung' phai con ban giu lai
kept={md[p] for p in md if not moves.get(p,('',''))[0].startswith(DUP)}
bad=[s for s,(d,w) in moves.items() if d.startswith(DUP) and md[s] not in kept]
dsts=[d.lower() for d,w in moves.values()]
clash=[d for d,w in moves.values() if os.path.exists(lp(d))]
print('moves',len(moves),'dup',sum(d.startswith(DUP) for d,w in moves.values()),'bad',bad,'dstdup',len(dsts)-len(set(dsts)),'clash',clash)
print('1.1 dup:',sum(s.startswith(X) for s in moves if moves[s][0].startswith(DUP)))
for s,(d,w) in moves.items():
    if not d.startswith(DUP): print('  ',s,'=>',d)
assert not bad and not clash and len(dsts)==len(set(dsts))
if '--go' not in sys.argv: sys.exit()
with open('undo_log.csv','a',newline='',encoding='utf-8-sig') as fh:
    w=csv.writer(fh); w.writerow(['duong_dan_cu','duong_dan_moi','ly_do','md5']); err=[]
    for s,(d,why) in moves.items():
        try:
            os.makedirs(os.path.dirname(lp(d)),exist_ok=True)
            assert not os.path.exists(lp(d))
            os.rename(lp(s),lp(d)); w.writerow([s,d,why,md[s]]); fh.flush()
        except Exception as e: err.append((s,str(e)[:150]))
print('errors',len(err),err[:10])
# don thu muc rong o cac nhanh khong chuan
for top in [A+'1.2. Hoa don dien tu & Bang ke',H+'cty gui','ket-qua','7. Sao luu tong hop',X+'ToKhai_04']:
    for root,ds,fs in os.walk(lp(top),topdown=False):
        try: os.rmdir(root)
        except OSError: pass
    print('con lai' if os.path.exists(lp(top)) else 'da bo thu muc rong',top)
now=[]
for root,ds,fs in os.walk(lp('')):
    for f in fs: now.append(hashlib.md5(open(os.path.join(root,f),'rb').read()).hexdigest())
print('so file',len(now),'/',len(md),'md5 khop',collections.Counter(now)==collections.Counter(md.values()))
import shutil
os.makedirs(lp(K+'sao-luu'),exist_ok=True)
shutil.copyfile('undo_log.csv',lp(K+'sao-luu/nhat-ky-di-chuyen-20261127.csv'))
