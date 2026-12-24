import json, sys, openpyxl
from pathlib import Path
c = json.load(open('ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json', encoding='utf-8'))
G = Path(c['thu_muc_ho_so'])
src = G/'2. HO SO NNT CUNG CAP'/'2.1. So ke toan tong hop va chi tiet'
dst = G/'4. KET QUA PHAN TICH'/'cau-thanh'/'chuan-hoa-20261216'
n = lambda v: float(v or 0) if not isinstance(v, str) else float(v.replace(',', '') or 0)
for y in (2024, 2025):
    ws = openpyxl.load_workbook(src/f'{y}-SO SACH.xlsx', read_only=True, data_only=True)['CAN DOI PHAT SINH']
    rows = [r for r in ws.iter_rows(values_only=True)]
    out = openpyxl.Workbook(); o = out.active; o.title = 'SO CAI'
    o.append([f'Sổ cái tài khoản (lập từ Bảng cân đối số phát sinh của công ty, năm {y})'])
    o.append([None, 'Diễn giải', 'Số tiền', None]); o.append([None, None, 'Nợ', 'Có'])
    cnt = 0; tot = [0]*6; bad = []
    for r in rows[10:]:
        tk = str(r[1]).strip() if r[1] is not None else ''
        if not tk.isdigit(): continue
        v = [n(x) for x in r[3:9]]
        if abs((v[0]-v[1]) + v[2]-v[3] - (v[4]-v[5])) > 5: bad.append((tk, v))
        o.append(['Tài khoản', f'{tk} - {r[2]}', None, None])
        o.append([None, '- Số dư đầu kỳ', v[0], v[1]])
        o.append([None, '- Cộng số phát sinh', v[2], v[3]])
        o.append([None, '- Số dư cuối kỳ', v[4], v[5]])
        cnt += 1
        if len(tk) == 3: tot = [a+b for a, b in zip(tot, v)]
    p = dst/f'SoCai_{y}_chuan_hoa_tu_CDPS_cong_ty.xlsx'
    out.save(p)
    print(y, 'TK', cnt, 'tong TK cap 3 (dk N,C, ps N,C, ck N,C):', [f'{x:,.0f}' for x in tot], 'lech dong', bad[:5], p.name)
