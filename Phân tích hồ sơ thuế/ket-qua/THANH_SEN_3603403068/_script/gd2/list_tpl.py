import openpyxl, sys
m = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP"
for f in ["KQ2.1_Phan_tich_CQT.xlsx", "KQ2.2_Phan_tich_ho_so_cty.xlsx"]:
    wb = openpyxl.load_workbook(m + "\\" + f)
    print("#####", f)
    for ws in wb.worksheets:
        nf = nv = 0
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    nf += 1
                elif c.value not in (None, ""):
                    nv += 1
        print(f"  {ws.title:32s} dim={ws.max_row}x{ws.max_column} formulas={nf} values={nv}")
