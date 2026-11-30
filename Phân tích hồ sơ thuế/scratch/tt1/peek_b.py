import openpyxl, xlrd, os
B = r'D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\ket-qua\cau-thanh\Tong_hop_HDDT_BangKe_3603403068_2024-2025.xlsx'
wb = openpyxl.load_workbook(B, read_only=True, data_only=True)
for n in ['Bang_ke_Mua_vao', 'Bang_ke_Ban_ra']:
    ws = wb[n]
    print('==', n)
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if i > 6: break
        print(i, [str(x)[:16] for x in r][:14])
CASE = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\2. HO SO NNT CUNG CAP\2.1 So ke toan"
for f in sorted(os.listdir(CASE)):
    print('F', f)
