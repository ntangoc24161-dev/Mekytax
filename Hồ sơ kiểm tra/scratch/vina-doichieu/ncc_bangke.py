import sys,collections; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\4. KET QUA PHAN TICH\Tong_hop_HDDT_BangKe_3602373999_2024-2025_3_giai_doan_20261201.xlsx"
wb=openpyxl.load_workbook(p,data_only=True)
ws=wb["Bang_ke_Mua_vao"]
agg=collections.defaultdict(lambda:[0,0,0,"",""])  # chua thue, thue, so dong, ten, cqt
for r in ws.iter_rows(min_row=4,values_only=True):
    mst=r[3]
    if not mst or str(mst).strip().lower().startswith("tổng"): continue
    m=str(mst).strip()
    a=agg[m]
    a[0]+= r[6] or 0; a[1]+= r[7] or 0; a[2]+=1
    if r[4]: a[3]=str(r[4])
    if r[10]: a[4]=str(r[10])
print("=== NCC can xac minh (theo bang ke) ===")
for m in ("0300942001-014","0300942001","3603548105"):
    if m in agg:
        a=agg[m]; print(f"  {m} | {a[3][:52]} | chua thue={a[0]:,} | thue={a[1]:,} | {a[2]} dong | CQT={a[4]}")
    else: print(f"  {m} | KHONG CO trong bang ke")
print("\n=== Moi MST co tien tien to 0300942001 (dien luc) ===")
for m,a in agg.items():
    if m.startswith("0300942001"): print(f"  {m} | {a[3][:52]} | {a[0]:,} | CQT={a[4]}")
# trang thai tu sheet Tong_hop_doi_tac
ws2=wb["Tong_hop_doi_tac"]
print("\n=== Trang thai tren Tong_hop_doi_tac ===")
for r in ws2.iter_rows(min_row=4,values_only=True):
    if r[2] and str(r[2]).strip() in ("0300942001-014","0300942001","3603548105"):
        print(f"  MST={r[2]} | {str(r[3])[:40]} | HDDT={r[5]} | BK={r[7]} | nguon={r[9]} | TT={r[10]} | CQT={r[11]}")
