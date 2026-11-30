import openpyxl, os
T = r'D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP'
for f in ['KQ1.2_Kiem_ke_ho_so_NNT.xlsx', 'KQ1.3_Danh_gia_ho_so.xlsx']:
    wb = openpyxl.load_workbook(os.path.join(T, f))
    for ws in wb.worksheets:
        print('==', f, ws.title, ws.max_row, ws.max_column)
        for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 3), values_only=True):
            print([str(x)[:22] for x in r if x is not None][:30])
