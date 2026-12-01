import xlrd
from pathlib import Path
RAW = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet")
sh = xlrd.open_workbook(str(RAW/"2025_S03b_DN_So_cai_(Hinh_thuc_Nhat_ky_chung).xls")).sheet_by_index(0)
for a,b in [(7905,7935),(8459,8500)]:
    print("-----", a, b)
    for r in range(a-1,b):
        v=[str(sh.cell_value(r,c))[:26] for c in range(sh.ncols) if str(sh.cell_value(r,c)).strip()]
        if v: print(r+1, v)
