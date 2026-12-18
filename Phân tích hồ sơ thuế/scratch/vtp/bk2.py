import json,openpyxl,re
from pathlib import Path
c=json.load(open('ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json',encoding='utf-8'))
d=next(p for p in (Path(c['thu_muc_ho_so'])/'2. HO SO NNT CUNG CAP').glob('2.5*'))
for f in sorted(d.glob('*.xlsx')):
    wb=openpyxl.load_workbook(f,read_only=True,data_only=True)
    for ws in wb.worksheets:
        rows=list(ws.iter_rows(values_only=True))
        data=[];other=[]
        for i,r in enumerate(rows[16:],17):
            r=list(r)+[None]*15
            if r[5] not in (None,'') and r[6] not in (None,''): data.append((i,r))
            elif any(x not in (None,'') for x in r): other.append((i,[x for x in r if x not in (None,'')]))
        print('==',f.name[:4],ws.title,'data',len(data),'ds',sum(x[1][10] for x in data if isinstance(x[1][10],(int,float))),'thue',sum(x[1][12] for x in data if isinstance(x[1][12],(int,float))),'khong_so',sum(1 for x in data if not isinstance(x[1][10],(int,float))))
        for x in data[:3]: print('  d',x[1][:14])
        for x in other[:40]: print('  o',x)
