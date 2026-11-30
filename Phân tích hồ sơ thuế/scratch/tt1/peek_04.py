import openpyxl
p = r'D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP\Bo_bieu_mau_chuan_phan_tich_ho_so_thue.xlsx'
ws = openpyxl.load_workbook(p, read_only=True, data_only=True)['04_Quy_tac_rui_ro'] if '04_Quy_tac_rui_ro' in openpyxl.load_workbook(p, read_only=True).sheetnames else None
wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
print(wb.sheetnames)
ws = wb.worksheets[3]
print(ws.title)
for i, r in enumerate(ws.iter_rows(values_only=True)):
    if i > 4: break
    print(i, [str(x)[:40] for x in r if x is not None])
