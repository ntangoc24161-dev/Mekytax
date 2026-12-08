import openpyxl,sys,json,datetime,re
sys.stdout.reconfigure(encoding='utf-8')
DS,NKC,HD,OUT=sys.argv[1:5]
ds=openpyxl.load_workbook(DS,data_only=True)
def rows(sn):
  out=[];grp=None
  for r in ds[sn].iter_rows(values_only=True):
    if isinstance(r[0],str) and (r[0].startswith(('A.','C.','Chi phí'))): grp=r[0]
    if isinstance(r[0],int):
      out.append(dict(grp=grp,mst=r[1],ten=r[2],so=str(r[3]),mh=r[4],tien=r[5],thue=r[7],ct=r[11],ghichu=r[12]))
  return out
inv={'CPBH':rows('PL_HD_2024'),'QLDN':rows('PL_HD_2025')}
# NKC dates by chung tu
nk=openpyxl.load_workbook(NKC,read_only=True); ctd={}
for sn in ('NKC_2024','NKC_2025'):
  for i,r in enumerate(nk[sn].iter_rows(values_only=True)):
    if i<9 or not r[1]: continue
    ctd.setdefault(str(r[1]).strip(), r[2] or r[0])
hd=openpyxl.load_workbook(HD,read_only=True); hdd={}
for i,r in enumerate(hd['HDDT_Mua_vao'].iter_rows(values_only=True)):
  if i<7 or r[2] is None: continue
  hdd.setdefault((str(r[5]),str(r[2]).lstrip('0')),r[3])
bkd={}
for i,r in enumerate(hd['Bang_ke_Mua_vao'].iter_rows(values_only=True)):
  if i<7 or r[1] is None: continue
  bkd.setdefault((str(r[4]),str(r[1]).lstrip('0')),r[2])
def d2s(d): return d.strftime('%d/%m/%Y') if isinstance(d,datetime.datetime) else str(d)
res={}
for k,L in inv.items():
  for x in L:
    key=(x['mst'],x['so'].lstrip('0'))
    nd=hdd.get(key) or bkd.get(key); x['src']='HĐĐT' if key in hdd else ('Bảng kê' if key in bkd else 'NKC')
    c=ctd.get(x['ct']); x['ngay_ct']=d2s(c) if c else None
    if nd is None: nd=c
    x['ngay']=d2s(nd) if nd else ''
    x['quy']=(c.month-1)//3+1 if isinstance(c,datetime.datetime) else None
    x['nam']=c.year if isinstance(c,datetime.datetime) else None
    x['grp_s']='A. Trả tiền mặt đạt ngưỡng' if x['grp'] and x['grp'].startswith('A.') else ('C. NCC trạng thái bất thường' if x['grp'] and x['grp'].startswith('C.') else 'NCC trạng thái bất thường')
  L.sort(key=lambda x:(x['quy'] or 9, datetime.datetime.strptime(x['ngay_ct'],'%d/%m/%Y') if x['ngay_ct'] else 0))
  res[k]=L
  agg={}
  for x in L: a=agg.setdefault((x['nam'],x['quy']),[0,0,0]); a[0]+=1;a[1]+=x['tien'];a[2]+=x['thue']
  print(k,agg,'missing ct',[x['ct'] for x in L if not x['ngay_ct']],'src',[x['src'] for x in L].count('HĐĐT'),len(L))
json.dump(res,open(OUT,'w',encoding='utf-8'),ensure_ascii=False,indent=0,default=str)
