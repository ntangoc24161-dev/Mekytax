import io, sys, openpyxl
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
SO = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wb = openpyxl.load_workbook(SO, data_only=True, read_only=True)
ws = wb['01_DA_BAN_HANH']
hdr = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
row = None
for r in ws.iter_rows(min_row=2, values_only=True):
    if r and any(str(x).strip()=='3602373999' for x in r if x is not None):
        row = r; break
for h, v in zip(hdr, row):
    if h and any(k in str(h) for k in ('Tong','Ten_NNT','MST','phat','truy','cham','So_QDKT','Ngay_QDKT','Ngay_ky_BBKT','Truong_doan')):
        print(f"{h} = {v!r}")
