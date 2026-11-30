exec(open('norm.py',encoding='utf-8').read())
for n,T in (('BM',BM),('BB',BB)):
    tot=[r for r in T if re.search('Số dòng|[Tt]ổng',str(r['So_HD'] or '')+str(r['Ten_DoiTac'] or '')[:12]+str(r['Ky_hieu_HD'] or ''))]
    print(n,len(T),'total-like rows',len(tot))
    for r in tot: print('   ',r['Nam'],r['Quy'],r['So_HD'],r['GT_chua_thue'],r['Thue_GTGT'],r['File_nguon'])
    s=collections.Counter(); c=collections.Counter()
    for r in T:
        if r in tot: continue
        s[(r['Nam'],r['Quy'])]+=num(r['GT_chua_thue']); c[(r['Nam'],r['Quy'])]+=1
    for k in sorted(s,key=str): print('  ',n,k,c[k],'%.0f'%s[k])
for n,T in (('HM',HM),('HB',HB)):
    st=collections.Counter(r['Trạng thái hóa đơn'] for r in T); print(n,len(T),st)
    print('  non-date',sum(1 for r in T if not isinstance(r['Ngày lập'],datetime.datetime)))
sup=collections.defaultdict(float)
for r in HM:
    if 'THIỆN NHI' in str(r['Tên người bán/Tên người xuất hàng']).upper() or '0316125326' in str(r['MST_chuan']):
        d=r['Ngày lập']; sup[(d.year,(d.month-1)//3+1)]+=num(r['Tổng tiền chưa thuế'])
print('TTN HM',sorted(sup.items()))
sup=collections.defaultdict(float);vat=collections.defaultdict(float)
for r in BM:
    if '0316125326' in str(r['MST_chuan']) or 'THIỆN NHI' in str(r['Ten_DoiTac']).upper(): sup[(r['Nam'],r['Quy'])]+=num(r['GT_chua_thue']); vat[(r['Nam'],r['Quy'])]+=num(r['Thue_GTGT'])
print('TTN BM',sorted(sup.items(),key=str)); print(sorted(vat.items(),key=str))
