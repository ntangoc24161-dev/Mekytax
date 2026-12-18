import sys, json, openpyxl
from pathlib import Path
sys.path[:0]=['skills/kiem-tra-cong-ho-so/scripts','skills/nhat-ky-chung-chuan-hoa/scripts','skills/phan-tich-ho-so-thue/scripts/bo_dung']
import thu_vien as tv, nkc
from nguon import HoSo
cfg=Path('ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json')
c=json.loads(cfg.read_text(encoding='utf-8'))
c['nguon']['bang_ke']="2. HO SO NNT CUNG CAP/2.5*/20*-BANG KE*.xlsx"
root=c['thu_muc_ho_so']
out=cfg.parent/'cau-thanh'; out.mkdir(exist_ok=True)
for y in ('2024','2025'):
    src=Path(root)/'2. HO SO NNT CUNG CAP'
    src=next(p for p in src.glob('2.1*'))/f'{y}-SO SACH.xlsx'
    wb=openpyxl.load_workbook(src,read_only=True,data_only=True)
    rows=[list(r) for r in wb['NHAT KY CHUNG'].iter_rows(values_only=True)]
    w=openpyxl.Workbook(); s=w.active; s.title='NKC'
    s.append(['Ngày ghi sổ','Chứng từ',None,'Diễn giải','Tài khoản',None,'Số tiền'])
    s.append([None,'Số','Ngày',None,'Nợ','Có',None])
    n=0; tong=0; bo=[]
    for i,r in enumerate(rows[10:],11):
        r=r+[None]*12
        tien=r[9]
        if not isinstance(tien,(int,float)) or not tien: continue
        if r[5] and r[6] and r[3]:
            s.append([r[3],r[2],r[3],r[4],str(r[5]),str(r[6]),tien]); n+=1; tong+=tien
        else: bo.append((i,r[1:10]))
    dich=out/f'NKC_{y}_chuan_hoa_tu_so_cong_ty.xlsx'
    w.save(dich)
    c['nguon'].setdefault('nkc',{})[y]=str(dich.resolve())
    L=nkc.doc_nkc(dich)
    print(y,'dong nguon giu',n,'tong',round(tong),'| but toan',len(L),'No',sum(x['no'] for x in L),'| bo qua',len(bo))
    for b in bo[:6]: print('   bo',b)
cfg.write_text(json.dumps(c,ensure_ascii=False,indent=1),encoding='utf-8')
h=HoSo(str(cfg))
fs=h.tep('bang_ke',nhieu=True); print('bang ke',[Path(f).name for f in fs])
for br in (False,True):
    d=tv.doc_bang_ke(fs,c['ky'],br); print('ban ra' if br else 'mua vao',len(d))
