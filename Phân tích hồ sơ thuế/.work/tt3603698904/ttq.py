exec(open('rawbk.py',encoding='utf-8').read())
import json
exec(open('norm.py',encoding='utf-8').read().split("def num")[0]) if False else None
X=json.load(open('xml_all.json',encoding='utf-8'))
X=X['recs']
D=collections.defaultdict(list)
for r in X:
    m=r['meta']
    if str(m.get('maTKhai')) in('01','842') and not r.get('dup'):
        def v(c):
            for p,x in r['vals'].items():
                if re.search(r'(^|/)ct%s$'%c,p): return float(x[0] or 0)
        D[m['kyKKhai']].append((int(m.get('soLan') or 0),m.get('ngayLapTKhai'),v(23),v(25)))
Q={'I':1,'II':2,'III':3,'IV':4}
tot=0
for f in sorted(os.listdir(lp(S[:-1]))):
    m=re.search(r'QU?[ÝY]?\s*\.?\s*(IV|III|II|I)\s*\.\s*(\d\d)',unicodedata.normalize('NFC',f))
    if not(m and 'MUA' in f.upper()): continue
    y,q=2000+int(m.group(2)),Q[m.group(1)]
    if y>2022: continue
    L=read(f)
    T=[g for g in L if '0316125326' in str(g.get('mst'))]
    nv=lambda a,k:sum(g[k] for g in a if isinstance(g.get(k),(int,float)))
    d=sorted(D.get('%d/%d'%(q,y),[]),key=lambda t:t[0])
    print('%dQ%d file GT %.0f VAT %.0f | TTN n=%d GT %.0f VAT %.0f'%(y,q,nv(L,'gt'),nv(L,'thue'),len(T),nv(T,'gt'),nv(T,'thue')))
    for t in d: print('      L%d %s [23]=%.0f [25]=%.0f'%t)
