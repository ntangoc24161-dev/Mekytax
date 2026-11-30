import os,json,hashlib,collections,datetime as dt
exec(open('move.py',encoding='utf-8').read().split("R=json")[0])
R=json.load(open('inventory.json',encoding='utf-8'))
old={r['md5'] for r in R}
root=lp('')
n=0
for a,_,fs in os.walk(root):
    for f in fs:
        p=os.path.join(a,f); n+=1
        h=hashlib.md5(open(p,'rb').read()).hexdigest()
        m=dt.datetime.fromtimestamp(os.path.getmtime(p))
        rel=p[len(root):].lstrip(os.sep)
        if h not in old or m>dt.datetime(2026,11,27,15,0): print('MOI/SUA',rel,m,h not in old)
print('tong',n)
