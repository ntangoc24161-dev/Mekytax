import json,zipfile,re,glob
from pathlib import Path
c=json.load(open('ket-qua/VINH_TRUONG_PHAT_3600854351/cau_hinh_ho_so.json',encoding='utf-8'))
root=Path(c['thu_muc_ho_so'])
d=root/'1. DU LIEU THO NGANH THUE'/'1.1. To khai XML'
def tom(n,b):
    t=b.decode('utf-8','ignore')
    g=lambda k: (re.findall(rf'<{k}>([^<]*)</{k}>',t) or [''])[0]
    print('  ',n[:70],'|',g('maTKhai'),g('tenTKhai')[:45],'|',g('kyKKhai'),g('loaiTKhai'),g('soLan'))
for f in sorted(d.iterdir()):
    if f.suffix.lower()=='.zip':
        print('ZIP',f.name)
        with zipfile.ZipFile(f) as z:
            for i in z.infolist():
                if i.file_size<20_000_000: tom(i.filename,z.read(i))
    elif re.match(r'(1122|CNV|GTGT 11320240224)',f.name): tom(f.name,f.read_bytes())
db=next(root.glob('3*/3.2*/Danh ba NNT*.xls')).read_bytes()
print('NNT trong danh ba', db.count(c['mst'].encode()))
