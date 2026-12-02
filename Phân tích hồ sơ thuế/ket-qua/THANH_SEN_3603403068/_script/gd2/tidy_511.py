import openpyxl
p = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\ket-qua\THANH_SEN_3603403068\KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
wb = openpyxl.load_workbook(p)
for ws in wb.worksheets:
    for row in ws.iter_rows(max_row=4):
        for c in row:
            if isinstance(c.value, str):
                c.value = c.value.replace("[Đủ | Một phần | Chưa có]", "Một phần").replace("Phiên bản KQ: v1", "Phiên bản KQ: v2")
ws = wb["KQ2_511_632"]
for r in range(20, ws.max_row + 1):
    if isinstance(ws[f"A{r}"].value, (int, float)):
        for col in "DEF":
            ws[f"{col}{r}"].number_format = "#,##0;-#,##0;0"
        if "TNHH" in str(ws[f"C{r}"].value or "") and len(str(ws[f"C{r}"].value)) > 40:
            ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 15, 27)
ws.column_dimensions["A"].width = 50
for r in (13, 15):
    ws.row_dimensions[r].height = 28
wb.save(p)
print("xong")
