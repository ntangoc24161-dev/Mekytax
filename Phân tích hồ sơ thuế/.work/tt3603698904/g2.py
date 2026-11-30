exec(open('rawbk.py',encoding='utf-8').read())
import json
X=json.load(open('xml_all.json',encoding='utf-8'))['recs']
for r in X:
    m=r['meta']
    if str(m.get('kyKKhai'))=='4/2021' and str(m.get('maTKhai')) in('01','842'):
        print(r['file'][-70:],r.get('dup'),m.get('maTKhai'),m.get('soLan'),m.get('loaiTKhai'),m.get('ngayLapTKhai'),m.get('ngayKy'),[(p.split('/')[-1],x[0]) for p,x in r['vals'].items() if p.split('/')[-1] in('ct23','ct25')])
d=rd('3. DU LIEU BO SUNG & TRA CUU QLT/3.4. Giai trinh & Ho so bo sung/Gui cty.xlsx')
wb=openpyxl.load_workbook(io.BytesIO(d),data_only=True)
for ws in wb:
    R=list(ws.iter_rows(values_only=True))
    print('SHEET',ws.title,len(R),R[:3])
    A=collections.defaultdict(lambda:[0,0,0])
    for r in R:
        mst=next((str(x).strip() for x in r if x and str(x).strip().startswith('0316125326')),None)
        if not mst: continue
        dt=next((x for x in r if isinstance(x,datetime.datetime)),None)
        if dt is None:
            s=next((str(x) for x in r if x and re.match(r'\d\d/\d\d/\d{4}',str(x))),None); dt=datetime.datetime.strptime(s[:10],'%d/%m/%Y') if s else None
        k=(dt.year,(dt.month-1)//3+1) if dt else None
        nums=[x for x in r if isinstance(x,(int,float))]
        a=A[k]; a[0]+=1
        a[1]+=r[5] if isinstance(r[5],(int,float)) else 0
        a[2]+=r[7] if isinstance(r[7],(int,float)) else 0
    for k in sorted(A,key=str): print(k,A[k][0],'%.0f %.0f'%(A[k][1],A[k][2]))
