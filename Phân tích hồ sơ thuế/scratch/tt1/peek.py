import openpyxl, os
base = r'D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP'
for f in ['KQ1.1_Kiem_ke_CQT.xlsx','KQ1.2_Kiem_ke_ho_so_NNT.xlsx','KQ1.3_Danh_gia_ho_so.xlsx']:
    wb = openpyxl.load_workbook(os.path.join(base, f))
    print('=====', f, wb.sheetnames)
    for ws in wb.worksheets:
        print('##', ws.title, ws.max_row, ws.max_column)
        for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 3), values_only=True):
            print('   ', [str(x)[:25] for x in r if x is not None][:22])
