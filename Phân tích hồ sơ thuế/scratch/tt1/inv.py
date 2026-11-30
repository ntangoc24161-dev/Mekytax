import os,hashlib,csv,sys
root=sys.argv[1]; out=sys.argv[2]
rows=[]
for d,_,fs in os.walk(root):
    for f in fs:
        p=os.path.join(d,f)
        h=hashlib.sha256(open(p,'rb').read()).hexdigest()
        rel=os.path.relpath(p,root)
        rows.append([rel,os.path.getsize(p),h])
with open(out,'w',newline='',encoding='utf-8') as fh:
    w=csv.writer(fh); w.writerow(['rel','size','sha256']); w.writerows(rows)
print(len(rows))
