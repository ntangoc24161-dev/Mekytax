exec(open('norm.py',encoding='utf-8').read())
import collections
for n,T in (('HM',HM),('BM',BM)):
    for r in T:
        mst=str(r.get('MST_chuan'))
        if mst=='0316125326':
            if n=='HM': print(n,str(r['Ngày lập'])[:10],r['Ký hiệu hóa đơn'],r['Số hóa đơn'],r['Tổng tiền chưa thuế'],r['Tổng tiền thuế'],r['Trạng thái hóa đơn'])
            else: print(n,r['Nam'],r['Quy'],str(r['Ngay_HD'])[:10],r['So_HD'],r['GT_chua_thue'],r['Thue_GTGT'],r['Thue_suat'],r['File_nguon'])
v=collections.Counter(); c=collections.Counter()
for r in BM:
    if r['Nam'] and 'Số dòng' not in str(r['So_HD']): v[(r['Nam'],r['Quy'])]+=num(r['Thue_GTGT'])
print('BM VAT', {k:round(x) for k,x in sorted(v.items())})
exec(open('peek.py',encoding='utf-8').read().split('def peek')[0])
import openpyxl,io
for p in ['3. DU LIEU BO SUNG & TRA CUU QLT/3.4. Giai trinh & Ho so bo sung/Gui cty.xlsx']:
    wb=openpyxl.load_workbook(io.BytesIO(rd(p)),data_only=True)
    s=collections.defaultdict(lambda:[0,0.0,0.0])
    for r in list(wb.worksheets[0].iter_rows(values_only=True))[1:]:
        k=(r[3],str(r[10])[:45]); s[k][0]+=1; s[k][1]+=num(r[5]); s[k][2]+=num(r[7])
    for k,x in sorted(s.items(),key=lambda a:-a[1][1])[:14]: print(k,x)
