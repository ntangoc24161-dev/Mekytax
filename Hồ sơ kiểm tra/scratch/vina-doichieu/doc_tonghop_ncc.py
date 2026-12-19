import sys; sys.stdout.reconfigure(encoding='utf-8')
import openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\4. KET QUA PHAN TICH\Tong_hop_HDDT_BangKe_3602373999_2024-2025_3_giai_doan_20261201.xlsx"
wb=openpyxl.load_workbook(p,data_only=True,read_only=True)
for ws in wb.worksheets:
    print(f"--- {ws.title} | {ws.max_row} dong x {ws.max_column} cot")
    for i,row in enumerate(ws.iter_rows(min_row=1,max_row=3,values_only=True),1):
        print("   r%d:"%i, [str(x)[:26] if x is not None else "" for x in row][:12])
