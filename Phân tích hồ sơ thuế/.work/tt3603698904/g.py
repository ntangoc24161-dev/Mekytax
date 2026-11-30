import openpyxl,io,warnings
warnings.filterwarnings('ignore')
exec(open('peek.py',encoding='utf-8').read().split('def peek')[0])
for p in ['3. DU LIEU BO SUNG & TRA CUU QLT/3.4. Giai trinh & Ho so bo sung/Gui cty.xlsx','3. DU LIEU BO SUNG & TRA CUU QLT/3.4. Giai trinh & Ho so bo sung/danh sách lọc lại.xlsx']:
    wb=openpyxl.load_workbook(io.BytesIO(rd(p)),data_only=True)
    for ws in wb:
        rows=[r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
        print('##',p.split('/')[-1],ws.title,len(rows))
        for r in rows[:6]+rows[-4:]: print('   ',[str(v)[:30] if v is not None else '' for v in r][:16])
