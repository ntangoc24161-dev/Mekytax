"""Kẻ bảng, tô tiêu đề, đánh dấu bất thường cho sheet KQ2_511_632 (sửa tại chỗ)."""
import os
import shutil
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import build_kq22 as k

SCR = Path(__file__).parent
DST = Path(os.environ.get("KQ_DIR") or k.OUT) / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
THIN = Side(style="thin", color="808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NAVY, SEC = "1F4E78", "D9E1F2"
RED = ("F8CBAD", "9C0006")
ORANGE = ("FFE699", "7F4F00")
GREEN = ("E2EFDA", "385723")


def style(c, bold=False, color="000000", fill=None, wrap=False, align=None, italic=False, size=10, border=True):
    c.font = Font(name="Times New Roman", size=size, bold=bold, color=color, italic=italic)
    c.fill = PatternFill("solid", fgColor=fill) if fill else PatternFill()
    c.alignment = Alignment(wrap_text=wrap, vertical="center", horizontal=align)
    c.border = BORDER if border else Border()


shutil.copy2(DST, SCR / "KQ2.2_truoc_dinh_dang.xlsx")
wb = openpyxl.load_workbook(DST)
ws = wb["KQ2_511_632"]
values = openpyxl.load_workbook(DST, data_only=True)["KQ2_511_632"]
last = max(r for r in range(20, ws.max_row + 1) if ws[f"A{r}"].value not in (None, "") and isinstance(ws[f"A{r}"].value, (int, float)))
for mr in list(ws.merged_cells.ranges):
    if mr.min_row <= 18:
        ws.unmerge_cells(str(mr))

style(ws["A1"], True, NAVY, size=13, border=False)
for r in (2, 3):
    style(ws[f"A{r}"], italic=True, size=10, border=False)
for r in (4, 18):
    for col in "ABCDEFGHI":
        style(ws[f"{col}{r}"], True, NAVY, SEC, border=False, size=11)

# Bảng tổng hợp theo năm (A5:D16)
ws["G5"].value = None
for col in "ABCD":
    style(ws[f"{col}5"], True, "FFFFFF", NAVY, True, "center")
for col in "EFG":
    for r in range(5, 17):
        ws[f"{col}{r}"].border = Border()
        ws[f"{col}{r}"].fill = PatternFill()
for r in range(6, 17):
    style(ws[f"A{r}"], True, wrap=True)
    for col in "BCD":
        c = ws[f"{col}{r}"]
        fmt = c.number_format
        style(c, r in (8, 9), align="right")
        c.number_format = fmt
    if r in (10, 11, 12):
        for col in "BCD":
            ws[f"{col}{r}"].value = "Không đủ dữ liệu"
            style(ws[f"{col}{r}"], color="808080", fill="EDEDED", align="center", italic=True)
for r in (13, 14, 15, 16):
    for col in "BCD":
        v = values[f"{col}{r}"].value
        if isinstance(v, (int, float)) and v > 0:
            c = ws[f"{col}{r}"]
            fill, color = RED if r >= 15 else ORANGE
            c.fill = PatternFill("solid", fgColor=fill)
            c.font = Font(name="Times New Roman", size=10, bold=True, color=color)
style(ws["A17"], italic=True, border=False)

# Bảng chi tiết theo hợp đồng
for col in "ABCDEFGHI":
    style(ws[f"{col}19"], True, "FFFFFF", NAVY, True, "center")
ws.row_dimensions[19].height = 42
n_loss = n_miss = 0
for r in range(20, last + 1):
    status, low = ws[f"G{r}"].value, ws[f"H{r}"].value
    tone = RED if low == "Có" else ORANGE if str(status).startswith("KHÔNG") else None
    n_loss += low == "Có"
    n_miss += str(status).startswith("KHÔNG")
    for col in "ABCDEFGHI":
        c = ws[f"{col}{r}"]
        fmt = c.number_format
        style(c, wrap=col in "BCI", fill=tone[0] if tone else None, color=tone[1] if tone and col in "GH" else "000000",
              bold=bool(tone) and col in "GH", align="center" if col in "AGH" else None)
        c.number_format = fmt
    if not tone:
        for col in "GH":
            c = ws[f"{col}{r}"]
            c.fill = PatternFill("solid", fgColor=GREEN[0])
            c.font = Font(name="Times New Roman", size=10, color=GREEN[1])
    longest = max(len(str(ws[f"I{r}"].value or "")) / 52, len(str(ws[f"C{r}"].value or "")) / 44, len(str(ws[f"B{r}"].value or "")) / 30)
    ws.row_dimensions[r].height = max(15, (int(longest) + 1) * 13.5)

leg = last + 2
ws[f"A{leg}"] = "Chú giải màu"
style(ws[f"A{leg}"], True, border=False)
for i, (tone, text) in enumerate(((RED, "Bất thường: hợp đồng có lãi gộp ≤ 0 (giá vốn không thấp hơn doanh thu)"),
                                  (ORANGE, "Cần giải trình: chỉ có doanh thu (không có 632) hoặc chỉ có giá vốn (không có 511)"),
                                  (GREEN, "Khớp theo hợp đồng và có lãi gộp dương")), 1):
    c = ws[f"A{leg + i}"]
    style(c, fill=tone[0])
    ws[f"B{leg + i}"] = text
    style(ws[f"B{leg + i}"], border=False)

for col, w in zip("ABCDEFGHI", (40, 30, 46, 18, 18, 18, 20, 22, 56)):
    ws.column_dimensions[col].width = w
for r in range(6, 17):
    ws.row_dimensions[r].height = 15
ws.row_dimensions[5].height = 28
ws.freeze_panes = "B6"
ws.sheet_view.showGridLines = True
wb.save(DST)
print("dong chi tiet", last - 19, "| lai gop <=0:", n_loss, "| chua ghep:", n_miss)
