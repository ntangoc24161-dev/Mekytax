exec(open('g4.py',encoding='utf-8').read().split("base='")[0])
import json
def show(p,n=7):
    try:
        for t,rows in sheets(p):
            R=[r for r in rows if any(v not in (None,'') for v in r)]
            print('== ',p.split('/')[-1],'[%s]'%t,len(R))
            for r in R[:n]: print('    ',[str(v)[:18] for v in r][:16])
    except Exception as e: print('ERR',p,e)
for d,n in [('1. DU LIEU THO NGANH THUE/1.3.',8),('1. DU LIEU THO NGANH THUE/1.4.',6),('2. HO SO NNT CUNG CAP/2.2.',8),('2. HO SO NNT CUNG CAP/2.3.',6),('2. HO SO NNT CUNG CAP/2.1.',8)]:
    top,sub=d.split('/')
    folder=[x for x in os.listdir(lp(top)) if x.startswith(sub)][0]
    for root,_,fs in os.walk(lp(top+'/'+folder)):
        for f in fs:
            rel=top+'/'+folder+'/'+os.path.relpath(os.path.join(root,f),lp(top+'/'+folder)).replace(os.sep,'/')
            if sub=='2.2.' and not ('2020' in f or '2022' in f): print('-- ',f); continue
            if sub=='2.1.' and not re.search('2025|2022_TK 1111|2021_So_nhat',f): print('-- ',f); continue
            if sub=='2.3.' and not re.search('2025|1121',f): print('-- ',f); continue
            show(rel,n)
X=json.load(open('xml_all.json',encoding='utf-8'))['recs']
for code in ('683','892','953'):
    a=[r for r in X if str(r['meta']['maTKhai'])==code]
    r=a[-1]; print('#####',code,len(a),r['file'],len(r['vals']))
    ks=list(r['vals']); 
    for k in ks[:25]+ks[-15:]: print('   ',k[-110:],r['vals'][k][:3])
