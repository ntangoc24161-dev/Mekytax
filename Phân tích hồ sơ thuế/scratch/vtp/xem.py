import openpyxl,glob,os
for f in sorted(glob.glob('ket-qua/VINH_TRUONG_PHAT_3600854351/**/KQ1.*_v1.xlsx',recursive=True)):
    wb=openpyxl.load_workbook(f,read_only=True,data_only=True)
    print('#',f,wb.sheetnames)
    for ws in wb.worksheets:
        rows=[r for r in ws.iter_rows(values_only=True) if any(x not in (None,'') for x in r)]
        n=ws.title
        if n in ('IN03','IN05','IN14') or 'KQ1.3' in f or 'KQ1_Kiem' in n:
            print('==',n,len(rows))
            lim=20 if ('Kha_nang' not in n) else 4
            for r in rows[:lim]: print('  ',[str(x)[:70] for x in r if x not in (None,'')])
            if 'Kha_nang' in n:
                for r in rows:
                    if any(x=='Bị chặn' for x in r): print('  CHAN',[str(x)[:90] for x in r if x not in (None,'')])
