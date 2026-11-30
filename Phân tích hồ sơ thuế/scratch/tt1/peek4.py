import openpyxl, os, json
base = r'D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP'
wb = openpyxl.load_workbook(os.path.join(base, 'KQ1.3_Danh_gia_ho_so.xlsx'))
for ws in wb.worksheets:
    print('##', ws.title, ws.max_row, ws.max_column)
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 14)):
        cells = [f"{c.coordinate}={str(c.value)[:30]}" for c in row if c.value is not None]
        if cells: print('  ', ' | '.join(cells)[:400])
d = json.load(open('xml_all.json', encoding='utf-8'))
ks = sorted({x.get('kyKKhai') for x in d}, key=str)
print('kyKKhai samples:', ks[:30])
print('vals keys sample:', sorted(d[1]['vals'].keys())[:30])
