import openpyxl, build_kq22 as k
from openpyxl.styles import Alignment
p = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
wb = openpyxl.load_workbook(p)
ws = wb["KQ2_TNCN_LD2"]
def find(prefix):
    return next(r for r in range(100, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith(prefix))
def widen(title, first_col, last_col):
    h = find(title) + 2          # dòng tiêu đề cột
    r = h
    width = sum(ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width or 13 for c in range(first_col, last_col + 1))
    while ws.cell(r, 1).value not in (None, ""):
        ws.merge_cells(start_row=r, start_column=first_col, end_row=r, end_column=last_col)
        c = ws.cell(r, first_col)
        if r > h:
            parts = str(c.value or "").split("; ")
            if len(str(c.value or "")) > width:
                c.value = "\n".join(parts)
            lines = sum(len(x) // int(width) + 1 for x in str(c.value or "").split("\n"))
            ws.row_dimensions[r].height = max(15, 13.5 * lines)
            c.alignment = Alignment(wrap_text=True, vertical="center")
            ws.cell(r, 5).alignment = Alignment(horizontal="center", vertical="center")
        r += 1
    return r - h - 1
print("Phan V:", widen("PHẦN V.", 11, 14), "| Phan VI:", widen("PHẦN VI.", 9, 14))
wb.save(p)
