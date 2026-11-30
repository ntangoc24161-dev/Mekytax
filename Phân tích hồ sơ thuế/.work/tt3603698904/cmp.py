exec(open('rawbk.py',encoding='utf-8').read())
Q={'I':1,'II':2,'III':3,'IV':4}
files=sorted(os.listdir(lp(S[:-1])))
qd={}
for f in files:
    m=re.search(r'QU?[ÝY]?\s*\.?\s*(IV|III|II|I)\s*\.\s*(\d\d)',unicodedata.normalize('NFC',f))
    if m and 'MUA' in f.upper(): qd[(2000+int(m.group(2)),Q[m.group(1)])]=f
yd=collections.defaultdict(list)
for f in files:
    m=re.search(r'(20\d\d)',f)
    if m and 'mua' in norm(f): 
        for g in read(f):
            if isinstance(g,tuple): print('ERR',f,g[3]); break
            d=g.get('ngay'); yd[int(m.group(1))].append(g)
def key(g): return (str(g['so']).lstrip('0'), str(g.get('mst') or '').replace('-','').strip().lstrip('0'), round(g['gt']))
ally=collections.Counter(key(g) for L in yd.values() for g in L)
for k in sorted(qd):
    L=read(qd[k])
    if L and isinstance(L[0],tuple): print('ERR',k,qd[k],L[0][2],L[0][3]); continue
    s=sum(g['gt'] for g in L); miss=[g for g in L if not ally[key(g)]]
    print(k,qd[k],len(L),'sum %.0f'%s,'VAT %.0f'%sum(g.get('thue') or 0 for g in L if isinstance(g.get('thue'),(int,float))),'| not in yearly:',len(miss),'%.0f'%sum(g['gt'] for g in miss))
    for g in sorted(miss,key=lambda g:-g['gt'])[:6]: print('      ',g.get('so'),str(g.get('ngay'))[:10],g.get('mst'),str(g.get('ten'))[:35],g['gt'],g.get('thue'),str(g.get('mh'))[:30])
