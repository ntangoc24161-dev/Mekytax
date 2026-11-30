import openpyxl
p = r'D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP\Bo_bieu_mau_chuan_phan_tich_ho_so_thue.xlsx'
wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
ws = wb['04_Quy_tac_rui_ro']
for i, r in enumerate(ws.iter_rows(values_only=True)):
    if i > 12: break
    print(i, [str(x)[:30] for x in r][:16])
