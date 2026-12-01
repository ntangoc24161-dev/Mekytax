import openpyxl, sys
m = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP\KQ2.2_Phan_tich_ho_so_cty.xlsx"
ws = openpyxl.load_workbook(m)[sys.argv[1]]
lo, hi = int(sys.argv[2]), int(sys.argv[3])
for row in ws.iter_rows(min_row=lo, max_row=hi):
    vals = [f"{c.coordinate}={str(c.value)[:70]}" for c in row if c.value not in (None, "")]
    if vals: print(" | ".join(vals[:10]))
