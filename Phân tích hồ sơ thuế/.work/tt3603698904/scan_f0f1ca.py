import openpyxl, os
A=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\Theo doi CVCBRR\SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx"
B=r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx"
MST="3603698904"
for path in [A,B]:
    wb=openpyxl.load_workbook(path, read_only=True, data_only=True)
    print("##", os.path.basename(path), [(ws.title, ws.max_row, ws.max_column) for ws in wb.worksheets])
    for ws in wb.worksheets:
        hits=[]
        for i,row in enumerate(ws.iter_rows(values_only=True),1):
            if any(v is not None and MST in str(v).replace(' ','') for v in row):
                hits.append((i,[str(v)[:30] for v in row[:10] if v is not None]))
        if hits:
            print("  sheet",ws.title,"hits",len(hits))
            for h in hits[:6]:
                print("    ",h)
