"""In ô của một sheet mẫu KQ2. Dùng: python tpl.py <21|22> <sheet> <dòng đầu> <dòng cuối> [độ dài]"""
import sys
import openpyxl

M = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP"
F = {"21": "KQ2.1_Phan_tich_CQT.xlsx", "22": "KQ2.2_Phan_tich_ho_so_cty.xlsx"}
ws = openpyxl.load_workbook(M + "\\" + F[sys.argv[1]])[sys.argv[2]]
lo, hi = int(sys.argv[3]), int(sys.argv[4])
n = int(sys.argv[5]) if len(sys.argv) > 5 else 60
for row in ws.iter_rows(min_row=lo, max_row=hi):
    vals = [f"{c.coordinate}={str(c.value)[:n]}" for c in row if c.value not in (None, "")]
    if vals:
        print(" | ".join(vals))
merged = [str(r) for r in ws.merged_cells.ranges if lo <= r.min_row <= hi]
print("MERGED:", merged[:40])
