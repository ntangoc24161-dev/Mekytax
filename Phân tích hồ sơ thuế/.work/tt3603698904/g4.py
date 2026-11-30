exec(open('rawbk.py',encoding='utf-8').read())
def sheets(p):
    d=rd(p)
    if d[:2]==b'PK':
        for ws in openpyxl.load_workbook(io.BytesIO(d),read_only=True,data_only=True): yield ws.title,ws.iter_rows(values_only=True)
    elif d[:4]==b'\xd0\xcf\x11\xe0':
        import xlrd
        b=xlrd.open_workbook(file_contents=d)
        for s in b.sheets(): yield s.name,(s.row_values(i) for i in range(s.nrows))
    else: print('?fmt',p,d[:20])
base='2. HO SO NNT CUNG CAP/2.1. So ke toan tong hop va chi tiet/'
for root,_,fs in os.walk(lp(base[:-1])):
    for f in fs:
        p=base+os.path.relpath(os.path.join(root,f),lp(base[:-1])).replace(os.sep,'/')
        if '2020' not in p: continue
        try:
            for t,rows in sheets(p):
                hit=[];n=0
                for r in rows:
                    n+=1
                    s=norm(' | '.join(str(x) for x in r if x not in(None,'')))
                    if 'tâm thiện' in s or 'cung ứng lao động' in s or 'dịch vụ lao động' in s or any(isinstance(x,(int,float)) and round(x) in(205000000,197272727,197558117,20499999,19727273,19755814) for x in r): hit.append(s[:200])
                print(f,t,n,'hits',len(hit)); print('\n'.join('    '+h for h in hit[:12]))
        except Exception as e: print('ERR',f,e)
