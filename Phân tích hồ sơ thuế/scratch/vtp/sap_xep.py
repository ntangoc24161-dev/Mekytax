import os,csv,hashlib
B='\\\\?\\G:\\Other computers\\My Laptop\\1. CONG TAC KIEM TRA\\1- KIEM TRA\\1. KIEM TRA TAI TRU SO NNT\\2026\\Dang kiem tra\\KE HOACH\\VINH_TRUONG_PHAT_3600854351-chua so-KHONG LIEN HE DUOC'
J=os.path.join
D=J(B,'4. KET QUA PHAN TICH','sao-luu','sap-xep-20261216')
def sha(p): return hashlib.sha256(open(p,'rb').read()).hexdigest()
log=[]
def mv(rel,sub,ly_do,goc=None):
    s=J(B,rel)
    if not os.path.exists(s): return
    if goc: assert sha(s)==sha(J(B,goc)),rel
    t=J(D,sub,os.path.basename(s)); assert not os.path.exists(t),t
    os.makedirs(os.path.dirname(t),exist_ok=True); os.rename(s,t)
    log.append((rel,os.path.relpath(t,B),ly_do))
T='1. DU LIEU THO NGANH THUE'; C='2. HO SO NNT CUNG CAP'; Q='3. DU LIEU BO SUNG & TRA CUU QLT'
mv(J(T,'1.2. Hoa don dien tu & Bang ke','HDDT.xlsx'),'trung-HDDT','Trùng tệp ở 1.2',J(T,'1.2. Hoa don dien tu','HDDT.xlsx'))
for n in ('bo sung','TB01   bo sung','BCTC   bo sung'):
    mv(J(Q,'3.4. Giai trinh & Ho so bo sung',n),'trung-3.4','Trùng tờ khai GTGT 12.2023',J(T,'1.1. To khai XML','GTGT 11320240224090833 12.2023 chinh thuc 1.xml'))
N=J(C,'2.3. Ngan hang & Dong tien')
for h,g in (('f86efa0e17d3c15a57a32a8e55111d88','BIDV 17.04.2024 DONG TK-2.jpg'),('fbc802ee38331f163b41ba60e27562ad','BIDV 17.04.2024 DONG TK-1.jpg'),('676a485fe68b0177710991a38c2f8b79','VCB 2025.jpg')):
    for n in os.listdir(J(B,N)):
        if h in n: mv(J(N,n),'trung-anh-ngan-hang','Trùng ảnh '+g,J(N,g))
mv(J(C,'2.5. Bang ke mua vao ban ra','Bang_ke_mua_vao_ban_ra_tong_hop_2021-2025.xlsx'),'tep-tong-hop-cu','Tệp tự tổng hợp, không phải công ty gửi')
mv(J(Q,'3.3. Tra cuu TNCN da nguon & Nhan su','Tong_hop_TNCN_va_danh_sach_NLD_3600854351.xlsx'),'trung-3.3','Trùng tệp ở 1.4',J(T,'1.4. Tong hop danh sach NLD theo QTT TNCN','Tong_hop_TNCN_va_danh_sach_NLD_3600854351.xlsx'))
for n in ('7. Sao luu tong hop','ket-qua'): mv(n,'thu-muc-cu','Kết quả cũ nằm ngoài cấu trúc')
e=J(B,T,'1.2. Hoa don dien tu & Bang ke')
if os.path.isdir(e) and not os.listdir(e): os.rmdir(e)
with open(J(D,'NHAT_KY_DI_CHUYEN.csv'),'w',newline='',encoding='utf-8-sig') as f:
    w=csv.writer(f); w.writerow(('Tu','Den','Ly do')); w.writerows(log)
for r in log: print(r[0],'->',r[2])
print(len(log))
