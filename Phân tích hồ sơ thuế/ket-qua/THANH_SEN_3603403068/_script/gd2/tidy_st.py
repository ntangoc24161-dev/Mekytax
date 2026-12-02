import re, openpyxl, build_kq22 as k
from openpyxl.utils import get_column_letter as L
for name, sheet in (("KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx", "KQ2_NCC_mua_vao"),
                    ("KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v4.xlsx", "1_NCC_F0_CanhBao")):
    wb = openpyxl.load_workbook(k.OUT / name)
    ws = wb[sheet]
    start = next(r for r in range(1, ws.max_row + 1) if "TRẠNG THÁI ĐĂNG KÝ THUẾ" in str(ws.cell(r, 1).value or ""))
    for c in range(5, 17):
        letter = L(c)
        ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0, 17)
    fixed = 0
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.startswith("Không có trong danh bạ"):
            ws.cell(r, 1).value = v.replace("). chưa biết", "), chưa biết")
            fixed += 1
    wb.save(k.OUT / name)
    print(sheet, "da sua", fixed)
