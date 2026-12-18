import openpyxl,glob,sys,collections,json
sys.path[:0]=['skills/kiem-tra-cong-ho-so/scripts','skills/phan-tich-ho-so-thue/scripts/bo_dung','skills/giai-doan-1-kiem-ke-danh-gia/scripts','skills/tong-hop-hddt-bang-ke-4-sheet/scripts']
base='ket-qua/VINH_TRUONG_PHAT_3600854351/'
def rd(p,s):
    wb=openpyxl.load_workbook(glob.glob(base+p)[0],read_only=True,data_only=True)
    return [r for r in wb[s].iter_rows(values_only=True) if any(x not in (None,'') for x in r)]
for p,s,n in (('KQ1.2*v1.xlsx','IN08_So_KeToan',8),('KQ1.2*v1.xlsx','IN11_Sao_ke_NH',8),('KQ1.1*v1.xlsx','IN03_ToKhai_GTGT',16),('KQ1.1*v1.xlsx','IN05_NLD_TNCN',10),('KQ1.1*v1.xlsx','IN00_Manifest',80)):
    R=rd(p,s); print('==',s,len(R))
    for r in R[:n]: print('  ',[str(x)[:60] for x in r if x not in (None,'')][:11])
import tong_hop_bang_ke as T, nguon as N
h=N.HoSo(base+'cau_hinh_ho_so.json'); print('NNT',T.danh_ba(h).get(h.mst))
