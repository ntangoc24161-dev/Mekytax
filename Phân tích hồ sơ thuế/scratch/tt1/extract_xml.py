import xml.etree.ElementTree as ET, os, json, re, hashlib
R=r'G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\1. DU LIEU THO NGANH THUE\1.1. To khai XML'
def leaves(path):
    t=ET.parse(path).getroot()
    d={}
    lst=[]
    for el in t.iter():
        tag=el.tag.split('}')[-1]
        if len(el)==0 and el.text and el.text.strip():
            lst.append((tag, el.text.strip()))
            d.setdefault(tag, el.text.strip())
    return d,lst
out=[]
seen=set()
for f in sorted(os.listdir(R)):
    p=os.path.join(R,f)
    h=hashlib.sha256(open(p,'rb').read()).hexdigest()
    dup = h in seen; seen.add(h)
    try:
        d,lst=leaves(p)
    except Exception as e:
        out.append({'file':f,'err':str(e)}); continue
    rec={'file':f,'sha':h,'dup_of_earlier':dup,'maTKhai':d.get('maTKhai'),'kyKKhai':d.get('kyKKhai'),'loaiTKhai':d.get('loaiTKhai'),'soLan':d.get('soLan'),'ngayLap':d.get('ngayLapTKhai'),'kieuKy':d.get('kieuKy'),'mst':d.get('mst'),'tenNNT':d.get('tenNNT')}
    # keep all ct values, first occurrence wins for tờ khai level
    rec['vals']={k:v for k,v in d.items()}
    rec['all']=lst if len(lst)<400 else lst[:400]
    out.append(rec)
json.dump(out,open('xml_all.json','w',encoding='utf-8'),ensure_ascii=False,indent=0)
for r in out:
    print(r.get('file'), r.get('maTKhai'), r.get('kyKKhai'), r.get('loaiTKhai'), r.get('soLan'), r.get('ngayLap'), 'DUP' if r.get('dup_of_earlier') else '', r.get('err',''))
