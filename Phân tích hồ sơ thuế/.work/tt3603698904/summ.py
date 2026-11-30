import json,collections,re
R=json.load(open('inventory.json',encoding='utf-8'))
d=collections.defaultdict(list)
for r in R: d[r['md5']].append(r)
seen=set()
for r in R:
    if '1.1. To khai XML' in r['rel'] or r['md5'] in seen: continue
    seen.add(r['md5'])
    x=r.get('x',{})
    yr=x.get('years') or {}
    h=x.get('head',[])
    others=[m for m in (x.get('msts') or {}) ]
    print(r['rel'].replace('2. HO SO NNT CUNG CAP','HS').replace('1. DU LIEU THO NGANH THUE','DL').replace('3. DU LIEU BO SUNG & TRA CUU QLT','BS'))
    print('   yr',','.join(f'{k[2:]}:{v}' for k,v in yr.items()),'| dup',len(d[r['md5']])-1,'| sh',len(x.get('sheets',[])), x.get('sheets',[['',0]])[0][1] if x.get('sheets') else 0,'|', ' // '.join(s[:55] for s in h[:3]))
