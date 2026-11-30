import json,collections,re
D=json.load(open('xml_all.json',encoding='utf-8'))['recs']
g=collections.defaultdict(list)
for r in D:
    m=r['meta']
    if m.get('maTKhai') in ('01','842','03','892','683','953','395','394','864','470'): g[(m['maTKhai'],m['kyKKhai'])].append(r)
SKIP=re.compile(r'TTinChung|TTinDVu|Signature|CKyDTu|ngayLapTKhai|ngayKy|nguoiKy|soLan|loaiTKhai')
def flat(r):
    d={}
    for k,v in r['vals'].items():
        if SKIP.search(k): continue
        d[k.replace('HSoThueDTu/HSoKhaiThue/','')]=v
    return d
def n(v):
    try: return float(v)
    except: return None
for key in sorted(g,key=lambda k:(k[0],k[1][-4:],k[1])):
    L=sorted(g[key],key=lambda r:(int(r['meta'].get('soLan') or 0),r['meta'].get('ngayLapTKhai') if re.match(r'\d{4}-',r['meta'].get('ngayLapTKhai','')) else '0'))
    if len(L)<2: continue
    print('\n#####',key,[(r['meta'].get('soLan'),r['meta'].get('ngayLapTKhai')) for r in L])
    for a,b in zip(L,L[1:]):
        x,y=flat(a),flat(b); ch=[]
        for k in sorted(set(x)|set(y)):
            u,v=x.get(k,[]),y.get(k,[])
            if u==v: continue
            nu=[n(i) for i in u]; nv=[n(i) for i in v]
            if len(u)<=3 and len(v)<=3:
                if all(i==0 for i in nu+nv if i is not None) and None not in nu+nv: continue
                if nu==nv and None not in nu: continue
                ch.append((k.split('/')[-2]+'/'+k.split('/')[-1],'|'.join(u)[:45],'|'.join(v)[:45]))
            else:
                su=sum(i for i in nu if i is not None); sv=sum(i for i in nv if i is not None)
                ch.append((k.split('/')[-2]+'/'+k.split('/')[-1],'n=%d sum=%.0f'%(len(u),su),'n=%d sum=%.0f'%(len(v),sv)))
        print(' --',a['meta'].get('soLan'),'->',b['meta'].get('soLan'),b['file'].split('/')[-1][:60],'changes',len(ch))
        for c in ch[:60]: print('    ',c[0],':',c[1],'=>',c[2])
