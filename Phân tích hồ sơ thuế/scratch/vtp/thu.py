import sys,json,collections
from pathlib import Path
B=Path.cwd()
p=B/'ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json'
c=json.loads(p.read_text(encoding='utf-8-sig'))
if not c['thu_muc_ho_so'].startswith('\\\\?\\'): c['thu_muc_ho_so']='\\\\?\\'+c['thu_muc_ho_so']
c['nguon']['bang_ke']='2. HO SO NNT CUNG CAP/2.5*/20??-BANG KE*.xlsx'; c['nguon'].pop('bang_ke_cty',None)
p.write_text(json.dumps(c,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
sys.path.insert(0,str(B/'skills/phan-tich-ho-so-thue/scripts/bo_dung'))
import nguon as N
h=N.HoSo(p)
ps=h.tep('bang_ke',nhieu=True); print(ps and [x.name for x in ps])
for ban in (False,True):
    r=N.tv.doc_bang_ke(ps,h.ky,ban)
    for y in (2024,2025):
        v=[x for x in r if x['ngay'].year==y]
        print('BR' if ban else 'MV',y,len(v),f"{sum(x['gt'] for x in v):,.0f}",f"{sum(x['thue'] for x in v):,.0f}",'khong MST',sum(1 for x in v if not x['mst']))
for y in (2024,2025):
    f=h.tep('nkc',y); print(f.name, [t for t,_ in N.tv.cac_sheet(f)])
    rows=dict(N.tv.cac_sheet(f))['NHAT KY CHUNG']
    for r in rows[:14]: print([x for x in r][:10])
