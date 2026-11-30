import openpyxl,re,os
base=r'G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\Theo doi CVCBRR\SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx'
ca=r'I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx'
def scan(path):
    print('##',os.path.basename(path))
    wb=openpyxl.load_workbook(path,read_only=True,data_only=True)
    for ws in wb.worksheets:
        n=0;hits=[]
        for r in ws.iter_rows(values_only=True):
            n+=1
            s=' | '.join(str(v) for v in r if v is not None)
            if '3603403068' in s or re.search(r'th[àa]nh\s*sen',s,re.I):
                hits.append(s[:300])
        print('  sheet',ws.title,'rows',n,'hits',len(hits))
        for h in hits[:5]: print('     ',h)
scan(base); scan(ca)
