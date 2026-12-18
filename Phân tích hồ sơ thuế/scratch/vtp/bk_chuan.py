import sys,json,shutil,openpyxl
from pathlib import Path
sys.path[:0]=['skills/kiem-tra-cong-ho-so/scripts','skills/nhat-ky-chung-chuan-hoa/scripts','skills/phan-tich-ho-so-thue/scripts/bo_dung']
import thu_vien as tv, nkc
from nguon import HoSo
cfg=Path('ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json')
c=json.loads(cfg.read_text(encoding='utf-8'))
root=Path(c['thu_muc_ho_so'])
rel='4. KET QUA PHAN TICH/cau-thanh/chuan-hoa-20261216'
out=root/rel; out.mkdir(parents=True,exist_ok=True)
for y in ('2024','2025'):
    cu=cfg.parent/'cau-thanh'/f'NKC_{y}_chuan_hoa_tu_so_cong_ty.xlsx'
    shutil.move(str(cu),str(out/cu.name))
    c['nguon']['nkc'][y]=f'{rel}/{cu.name}'
    src=next(next(root.joinpath('2. HO SO NNT CUNG CAP').glob('2.5*')).glob(f'{y}-BANG KE*.xlsx'))
    wb=openpyxl.load_workbook(src,read_only=True,data_only=True)
    w=openpyxl.Workbook(); w.remove(w.active)
    for ten,dich in (('MUA VAO','Bang_ke_Mua_vao'),('BAN RA','Bang_ke_Ban_ra')):
        s=w.create_sheet(dich)
        s.append(['So_HD','Ngay_HD','MST_goc','Ten_DoiTac','Mat_hang','GT_chua_thue','Thue_GTGT','Ky_hieu','Thue_suat','Ghi_chu_so','Dong_nguon'])
        for i,r in enumerate(wb[ten].iter_rows(min_row=17,values_only=True),17):
            r=list(r)+[None]*15
            if r[5] in (None,'') or r[6] in (None,''): continue
            s.append([r[5],r[6],r[8],r[7],r[9],r[10],r[12],r[4],r[11],r[13],i])
    w.save(out/f'BangKe_{y}_chuan_hoa.xlsx')
c['nguon']['bang_ke']=rel+'/BangKe_*_chuan_hoa.xlsx'
cfg.write_text(json.dumps(c,ensure_ascii=False,indent=1),encoding='utf-8')
h=HoSo(str(cfg))
fs=h.tep('bang_ke',nhieu=True); print('bk',len(fs))
for br in (False,True):
    d=tv.doc_bang_ke(fs,h.ky,br)
    for y in (2024,2025):
        e=[x for x in d if x['ngay'].year==y]; print('BAN' if br else 'MUA',y,len(e),round(sum(x['gt'] for x in e)),round(sum(x['thue'] for x in e)))
for y in h.ky:
    p=h.tep('nkc',y) if str(y) in c['nguon']['nkc'] else None
    print(y,'nkc',len(nkc.doc_nkc(p)) if p else None)
