exec(open('rawbk.py',encoding='utf-8').read())
d=rd('3. DU LIEU BO SUNG & TRA CUU QLT/3.4. Giai trinh & Ho so bo sung/Gui cty.xlsx')
R=list(openpyxl.load_workbook(io.BytesIO(d),data_only=True).active.iter_rows(values_only=True))[2:]
c=collections.Counter(tuple(str(x) for x in r[:8]) for r in R if r[3] and '0316125326' in str(r[3]))
print('TTN unique',len(c),collections.Counter(c.values()))
print('other',[ (r[0],str(r[1])[:10],r[3],r[5],r[7]) for r in R if r[3] and '0316125326' not in str(r[3])][:12])
print('non-TTN years',collections.Counter(r[1].year for r in R if isinstance(r[1],datetime.datetime) and '0316125326' not in str(r[3])))
wb=openpyxl.load_workbook(io.BytesIO(rd('4. KET QUA PHAN TICH/cau-thanh/Tong_hop_HDDT_BangKe_3603698904_2020-2025.xlsx')),read_only=True,data_only=True)
it=wb['Bang_ke_Mua_vao'].iter_rows(values_only=True); next(it);next(it);h=next(it)
L=[dict(zip(h,r)) for r in it]
for q in (2,3,4):
    S_=[x for x in L if str(x['Nam'])=='2020' and str(x['Quy']).strip('Qq')==str(q) and not re.search('Số dòng',str(x['So_HD']))]
    z=[x for x in S_ if isinstance(x['GT_chua_thue'],(int,float)) and x['GT_chua_thue']>3e7 and not x['Thue_GTGT']]
    print('2020 Q',q,len(S_),'VAT0 big:',len(z))
    for x in z: print('     ',x['So_HD'],str(x['Ngay_HD'])[:10],x['MST_chuan'],str(x['Ten_DoiTac'])[:40],x['GT_chua_thue'],str(x['Mat_hang'])[:30])
