import openpyxl,glob,sys
out=open(sys.argv[1],'w',encoding='utf-8')
for f in sorted(glob.glob(sys.argv[2])):
    wb=openpyxl.load_workbook(f)
    out.write(f'=== {f}\n')
    for ws in wb.worksheets:
        out.write(f'  -- {ws.title} rows={ws.max_row} cols={ws.max_column}\n')
        for r in ws.iter_rows(min_row=1,max_row=min(ws.max_row,4),values_only=True):
            vals=[str(v)[:24] for v in r if v is not None]
            if vals: out.write('     '+' | '.join(vals[:40])+'\n')
out.close()
