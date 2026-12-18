import json,re,zipfile
from pathlib import Path
c=json.load(open('ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json',encoding='utf-8'))
d=Path(c['thu_muc_ho_so'])/'1. DU LIEU THO NGANH THUE'/'1.1. To khai XML'
for f in sorted(d.iterdir()):
    if f.suffix.lower()!='.xml': print('KHAC',f.name); continue
    t=f.read_bytes().decode('utf-8','ignore')
    g=lambda k:(re.findall(rf'<{k}>([^<]*)</{k}>',t) or [''])[0]
    print(g('maTKhai'),'|',g('tenTKhai')[:60],'|',g('kieuKy'),g('kyKKhai'),g('kyKKhaiTuNgay'),g('kyKKhaiDenNgay'),'|',g('loaiTKhai'),g('soLan'),'|',g('mst'),'|',g('ngayLapTKhai')[:10],'|',f.name[:55])
