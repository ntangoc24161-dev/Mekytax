import json,collections,openpyxl,io,os,warnings
warnings.filterwarnings('ignore')
exec(open('peek.py',encoding='utf-8').read().split('def peek')[0].split("warnings.filterwarnings('ignore')")[1])
R=json.load(open('inventory.json',encoding='utf-8'))
by=collections.defaultdict(list)
for r in R: by[r['md5']].append(r['rel'])
now=[os.path.relpath(os.path.join(a,f),B).replace(os.sep,'/') for a,_,fs in os.walk(B) for f in fs]
print('now',len(now),'diff',set(now)^{r['rel'] for r in R})
seen=set()
for r in R:
    p=r['rel']
    if p.startswith('1. DU LIEU THO NGANH THUE/1.1.') and not any(x in p for x in ('bo sung','SS-','2.1.')): continue
    others=[o for o in by[r['md5']] if o!=p]
    print(r['md5'][:6],r['size'],p.replace('1. DU LIEU THO NGANH THUE','@1').replace('2. HO SO NNT CUNG CAP','@2').replace('3. DU LIEU BO SUNG & TRA CUU QLT','@3').replace('4. KET QUA PHAN TICH','@4'),'x%d'%len(others) if others else '')
for f in ['TK 1111.xlsx','TK 1221.xlsx','So_tien_gui_ngan_hang.xlsx','Tk 1331.xlsx','So_nhat_ky_chung.xlsx']:
    wb=openpyxl.load_workbook(io.BytesIO(rd('2. HO SO NNT CUNG CAP/cty gui/NĂM 2025/'+f)),read_only=True,data_only=True)
    ws=wb.worksheets[0]; ws.reset_dimensions()
    rows=[r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
    print('==',f,len(rows))
    for r in rows[:9]+rows[-2:]: print('   ',[str(v)[:30] for v in r if v is not None][:9])
