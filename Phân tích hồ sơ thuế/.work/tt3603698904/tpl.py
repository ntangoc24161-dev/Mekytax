import openpyxl,glob,warnings
warnings.filterwarnings('ignore')
for f in sorted(glob.glob('thu-muc-mau-ho-so-doanh-nghiep/MAU_FILE_TONG_HOP/KQ*.xlsx')):
    wb=openpyxl.load_workbook(f)
    print('\n=====',f)
    for ws in wb:
        hdr=None
        rows=list(ws.iter_rows(max_row=min(ws.max_row,6),values_only=True))
        print('--',ws.title,ws.max_row,ws.max_column,'CF',len(ws.conditional_formatting))
        for i,r in enumerate(rows[:4]): 
            if any(v is not None for v in r): print('   ',i+1,[str(v)[:40] for v in r if v is not None][:45])
