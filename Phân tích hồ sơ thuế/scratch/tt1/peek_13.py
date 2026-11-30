import openpyxl, os
T = r'D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP\KQ1.3_Danh_gia_ho_so.xlsx'
wb = openpyxl.load_workbook(T)
for name, rows in [('KQ1_Kiem_ke', range(1, 22)), ('KQ1_Kha_nang_phan_tich', range(1, 12)), ('KQ1_De_nghi_bo_sung', range(1, 12))]:
    ws = wb[name]
    print('==', name, ws.merged_cells.ranges if len(ws.merged_cells.ranges) < 12 else len(ws.merged_cells.ranges))
    for r in rows:
        vals = [(c.coordinate, str(c.value)[:26]) for c in ws[r] if c.value is not None]
        if vals: print(vals)
