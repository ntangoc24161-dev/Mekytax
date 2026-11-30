import os,json,csv,hashlib,collections,re
exec(open('move.py',encoding='utf-8').read().split("R=json")[0])
R=json.load(open('inventory.json',encoding='utf-8'))
m={r[0]:r[1] for r in list(csv.reader(open('undo_log.csv',encoding='utf-8-sig')))[1:]}
exp={m.get(r['rel'],r['rel']):r['md5'] for r in R}
root=lp('')
cur={}
for a,_,fs in os.walk(root):
    for f in fs:
        p=os.path.join(a,f); cur[p[len(root):].lstrip(os.sep).replace(os.sep,'/')]=hashlib.md5(open(p,'rb').read()).hexdigest()
inv={v:k for k,v in exp.items()}
for p in sorted(set(cur)-set(exp)): print('+',p,'| cung noi dung voi:',inv.get(cur[p]))
for p in sorted(set(exp)-set(cur)): print('-',p)
for p in set(exp)&set(cur):
    if exp[p]!=cur[p]: print('~',p)
