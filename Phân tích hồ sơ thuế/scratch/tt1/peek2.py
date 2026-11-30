import openpyxl, xlrd, os, json
R = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068"
def xl(path, n=6):
    try:
        if path.lower().endswith('.xls'):
            bk = xlrd.open_workbook(path)
            for sh in bk.sheets()[:2]:
                print('##', os.path.basename(path), '|', sh.name, sh.nrows, sh.ncols)
                for i in range(min(n, sh.nrows)):
                    print('   ', [str(x)[:16] for x in sh.row_values(i) if str(x).strip()][:14])
        else:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            for ws in wb.worksheets[:2]:
                print('##', os.path.basename(path), '|', ws.title, ws.max_row, ws.max_column)
                for i, r in enumerate(ws.iter_rows(values_only=True)):
                    if i >= n: break
                    print('   ', [str(x)[:16] for x in r if x is not None][:14])
    except Exception as e:
        print('ERR', os.path.basename(path), e)
for rel in [r"1. DU LIEU THO NGANH THUE\1.2. Hoa don dien tu\HDDT_MUAVAO_CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN.xlsx",
            r"2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet\2025_So_nhat_ky_chung.xls",
            r"2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet\2025_So_tien_gui_ngan_hang.xls",
            r"2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet\2025_So_ke_toan_chi_tiet_quy_tien_mat.xls",
            r"2. HO SO NNT CUNG CAP\2.2. Kho - Chi phi - Gia thanh\2025_TONG_HOP_TON_KHO.xlsx"]:
    xl(os.path.join(R, rel), 5)
