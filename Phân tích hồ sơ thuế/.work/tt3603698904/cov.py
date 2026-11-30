import os,re,collections
exec(open('move.py',encoding='utf-8').read().split("R=json")[0])
x='1. DU LIEU THO NGANH THUE/1.1. To khai XML'
c=collections.defaultdict(set)
for f in os.listdir(lp(x)):
    if f.lower().endswith('.xml'):
        t=open(lp(x+'/'+f),encoding='utf-8',errors='ignore').read()
        g=lambda k:(re.search(r'<%s>\s*([^<]*?)\s*</'%k,t) or [0,''])[1]
        c[g('tenTKhai')[:75]].add(g('kyKKhai'))
for k,v in sorted(c.items()): print(k,'|',sorted(v,key=lambda s:(s[-4:],s)))
for top in sorted(os.listdir(lp(''))):
    print('##',top)
    for s in sorted(os.listdir(lp(top))) if os.path.isdir(lp(top)) else []:
        p=lp(top+'/'+s)
        print('  ',s, sum(len(fs) for _,_,fs in os.walk(p)) if os.path.isdir(p) else '')
