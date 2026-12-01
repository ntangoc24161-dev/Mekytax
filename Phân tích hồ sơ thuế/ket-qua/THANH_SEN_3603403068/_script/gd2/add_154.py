"""Thêm TK 154 vào Phần 3 của KQ2_Kho_Gia_thanh (cột K mới), tổng tồn kho sổ = 152 + 154 + 155."""
import shutil
from copy import copy
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font
import build_kq22 as k
import build_books as m

SCR = Path(__file__).parent
with open(k.DST, "r+b"):
    pass
shutil.copy2(k.DST, SCR / "KQ2.2_truoc_them_154.xlsx")
ck154 = {y: m.parse_so_cai(m.find_file(m.F21, y, "s03b"), y)["154"]["ck"][0] for y in (2024, 2025)}
wb = openpyxl.load_workbook(k.DST)
ws = wb["KQ2_Kho_Gia_thanh"]
assert str(ws["D33"].value).startswith("Tổng HTK sổ"), ws["D33"].value
assert all(ws.cell(r, 11).value in (None, "") for r in range(33, 44)), "cột K phần 3 đang có dữ liệu"

ws["A31"] = ("PHẦN 3. ĐỐI CHIẾU TỒN KHO SỔ (TK 152 + 154 + 155) VỚI CHỈ TIÊU HÀNG TỒN KHO BCTC ([141] / ct140) - "
             "TK 154 thêm theo yêu cầu cán bộ, mẫu gốc chỉ có 152 + 155")
ws["D33"] = "Tổng HTK sổ (152 + 154 + 155)"
ws["K33"] = "Chi phí SXKD dở dang TK 154 (CK, thành tiền)"
ws["K33"]._style = copy(ws["B33"]._style)
for r in range(34, 44):
    ws[f"K{r}"]._style = copy(ws[f"B{r}"]._style)
    ws[f"K{r}"].number_format = "#,##0"
    ws[f"D{r}"] = f'=IF(COUNT(B{r},C{r},K{r})<3,"",B{r}+C{r}+K{r})'
for r, y in ((34, 2024), (35, 2025)):
    ws[f"K{r}"] = ck154[y]

note = {
    34: "Tồn kho sổ = TK 152 + TK 154 + TK 155 (công ty không có TK 155, ghi 0). TK 154 theo sổ cái.",
    35: ("Tồn kho sổ = TK 152 + TK 154 + TK 155 (không có TK 155, ghi 0). BCTC 2025 theo bản công ty cung cấp (ký 15/09/2026), "
         "cán bộ chỉ định. Bản trong dữ liệu cơ quan thuế (ký 31/03/2026) ghi HTK [140] = 9.461.170.832; chưa thấy bản mới được nộp, cần tra."),
}
for r, text in note.items():
    ws[f"J{r}"] = text
    ws[f"J{r}"].alignment = Alignment(wrap_text=True, vertical="center")
    ws[f"J{r}"].font = Font(name="Times New Roman", size=10)
    ws.row_dimensions[r].height = max(30, 13.5 * (len(text) // 70 + 1))
ws.column_dimensions["J"].width = 70
ws.column_dimensions["K"].width = max(ws.column_dimensions["K"].width or 0, 24)
ws.row_dimensions[33].height = 44
for c in ("D33", "K33"):
    ws[c].alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
wb.save(k.DST)
print("TK 154:", {y: f"{v:,.0f}" for y, v in ck154.items()})
