import openpyxl, os, re, unicodedata
A=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\Theo doi CVCBRR\SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx"
B=r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx"
def norm(s):
    s=unicodedata.normalize('NFD',str(s)); s=''.join(c for c in s if unicodedata.category(c)!='Mn')
    return re.sub(r'\s+',' ',s.replace('Đ','D').replace('đ','d')).upper()
keys=['PHUC NGUYEN TIEN','NGUYEN TIEN']
wb=openpyxl.load_workbook(A, read_only=True, data_only=True)
for name in ['F0','F1']:
    ws=wb[name]
    rows=list(ws.iter_rows(values_only=True, max_row=8))
    print(name,'header rows 1-7:')
    for r in rows[:7]: print('   ',[str(v)[:18] for v in r if v is not None][:14])
for path,label in [(A,'A'),(B,'B')]:
    wb=openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        n=0
        for i,row in enumerate(ws.iter_rows(values_only=True),1):
            txt=norm(' | '.join(str(v) for v in row if v is not None))
            if any(k in txt for k in keys):
                n+=1
                if n<=4: print(label,ws.title,i,txt[:200])
        if n: print(label,ws.title,'name-hits',n)
