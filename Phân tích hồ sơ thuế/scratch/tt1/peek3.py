import openpyxl, xlrd, os
R = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068"
def rows(path, n):
    if path.lower().endswith('.xls'):
        sh = xlrd.open_workbook(path).sheets()[0]
        return [sh.row_values(i) for i in range(min(n, sh.nrows))], sh.nrows
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    out = []; cnt = 0
    for r in ws.iter_rows(values_only=True):
        cnt += 1
        if cnt <= n: out.append(list(r))
    return out, cnt
for rel, n in [(r"1. DU LIEU THO NGANH THUE\1.2. Hoa don dien tu\HDDT_MUAVAO_CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN.xlsx", 9),
               (r"1. DU LIEU THO NGANH THUE\1.2. Hoa don dien tu\HDDT_BAN RA_CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN.xlsx", 9),
               (r"2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet\2025_So_nhat_ky_chung.xls", 14),
               (r"2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet\2025_So_tien_gui_ngan_hang.xls", 12),
               (r"2. HO SO NNT CUNG CAP\2.1. So ke toan tong hop va chi tiet\2025_S03b_DN_So_cai_(Hinh_thuc_Nhat_ky_chung).xls", 12)]:
    try:
        rr, total = rows(os.path.join(R, rel), n)
        print('=====', os.path.basename(rel), 'rows=', total)
        for i, r in enumerate(rr):
            print(i, [str(x)[:14] for x in r][:16])
    except Exception as e:
        print('ERR', rel[-40:], e)
