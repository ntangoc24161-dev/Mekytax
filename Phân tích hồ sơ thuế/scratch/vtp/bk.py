import json,sys,openpyxl
from pathlib import Path
c=json.load(open('ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json',encoding='utf-8'))
d=next(p for p in (Path(c['thu_muc_ho_so'])/'2. HO SO NNT CUNG CAP').glob('2.5*'))
for f in sorted(d.glob('*.xlsx')):
    wb=openpyxl.load_workbook(f,read_only=True,data_only=True)
    for ws in wb.worksheets:
        rows=list(ws.iter_rows(values_only=True))
        print('==',f.name,ws.title,len(rows))
        for r in rows[:16]: print('  ',r[:14])
        for r in rows[-5:]: print('  end',r[:14])
