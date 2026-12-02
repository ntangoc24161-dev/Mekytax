import xlrd, openpyxl
from pathlib import Path
R = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\2. HO SO NNT CUNG CAP")
def raw(path, rows, sheet=0):
    sh = xlrd.open_workbook(str(R/path)).sheet_by_index(sheet)
    for r in rows:
        print(r, [(i, str(sh.cell_value(r-1,i))[:18]) for i in range(sh.ncols) if str(sh.cell_value(r-1,i)).strip()])
print("== S03b 2025 511 rows"); raw("2.1. So ke toan tong hop va chi tiet/2025_S03b_DN_So_cai_(Hinh_thuc_Nhat_ky_chung).xls", [9,10,11,14,7921])
print("== S07a 2024 cash"); raw("2.1. So ke toan tong hop va chi tiet/2024_So_ke_toan_chi_tiet_quy_tien_mat.xls", [8,9,12,13])
print("== S08 2025 bank"); raw("2.1. So ke toan tong hop va chi tiet/2025_So_tien_gui_ngan_hang.xls", [8,9,11,12])
