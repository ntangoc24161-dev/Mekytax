import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\4. KET QUA PHAN TICH\Tong_hop_HDDT_BangKe_3602373999_2024-2025_3_giai_doan_20261201.xlsx"
wb=openpyxl.load_workbook(p,data_only=True)
ws=wb["Tong_hop_trang_thai_rui_ro"]
for row in ws.iter_rows(values_only=True):
    if any(x is not None for x in row): print(" | ".join(str(x) if x is not None else "" for x in row))
