import glob,os,re,json,hashlib,xml.etree.ElementTree as ET
B="G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/Dang kiem tra/KE HOACH/PHUC_NGUYEN_TIEN_3603698904"
def lp(p): return chr(92)*2+'?'+chr(92)+os.path.abspath(p)
def tag(e): return e.tag.split('}')[-1]
out=[];seen={};bad=[]
for root,_,fs in os.walk(B+'/1. DU LIEU THO NGANH THUE'):
    for f in fs:
        if not f.lower().endswith('.xml'): continue
        p=os.path.join(root,f); d=open(lp(p),'rb').read(); h=hashlib.md5(d).hexdigest()
        rel=os.path.relpath(p,B).replace(os.sep,'/')
        if h in seen: seen[h]['dup'].append(rel); continue
        try: x=ET.fromstring(d)
        except Exception as e: bad.append((rel,str(e))); continue
        rec={'file':rel,'md5':h,'dup':[],'vals':{},'meta':{}}
        for e in x.iter():
            t=tag(e)
            if t in ('maTKhai','tenTKhai','loaiTKhai','soLan','kyKKhai','ngayLapTKhai','ngayKy','moTaBMau') and (e.text or '').strip(): rec['meta'].setdefault(t,e.text.strip())
        def walk(e,path):
            kids=list(e)
            if not kids:
                v=(e.text or '').strip()
                if v: rec['vals'].setdefault(path,[]).append(v)
            for k in kids: walk(k,path+'/'+tag(k))
        walk(x,tag(x))
        seen[h]=rec; out.append(rec)
json.dump({'recs':out,'bad':bad},open('xml_all.json','w',encoding='utf-8'),ensure_ascii=False)
import collections
print(len(out),'unique;',sum(len(r['dup']) for r in out),'dups; bad',bad)
c=collections.Counter((r['meta'].get('maTKhai'),r['meta'].get('tenTKhai','')[:60]) for r in out)
for k,v in c.items(): print(v,k)
for r in sorted(out,key=lambda r:(r['meta'].get('maTKhai',''),r['meta'].get('kyKKhai','')[-4:],r['meta'].get('kyKKhai',''),r['meta'].get('soLan',''))):
    m=r['meta']; print(m.get('maTKhai'),m.get('kyKKhai'),m.get('loaiTKhai'),m.get('soLan'),m.get('ngayLapTKhai'),m.get('ngayKy','')[:10],r['file'].split('/')[-1][:70])
