"""Ghi sheet KQ2_NhapKho_HoaDon vào KQ2.2."""
import shutil
from collections import defaultdict
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import build_kq3 as b3

SCR = Path(__file__).parent
exec(compile((SCR / "nk.py").read_text(encoding="utf-8"), "nk", "exec"))
KQ22 = k.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
SHEET = "KQ2_NhapKho_HoaDon"
with open(KQ22, "r+b"):
    pass
shutil.copy2(KQ22, SCR / "KQ2.2_truoc_nhapkho_2.xlsx")
wb = openpyxl.load_workbook(KQ22)
if SHEET in wb.sheetnames:
    del wb[SHEET]
ws = wb.create_sheet(SHEET, wb.sheetnames.index("KQ2_Kho_Gia_thanh") + 1)
b3.title(ws, f"NHẬP KHO - SỔ MUA HÀNG - HÓA ĐƠN MUA VÀO - MST {k.m.b.MST} - kỳ {k.m.b.KY}",
         "Nguồn: tổng hợp tồn kho (2.2), sổ chi tiết mua hàng và sổ cái (2.1), HĐĐT, bảng kê. HĐĐT chỉ có tổng theo hóa đơn, "
         "không có dòng hàng, nên đối chiếu mặt hàng qua sổ mua hàng. Dấu hiệu cần xác minh, chưa phải kết luận.")
NOTE = Font(name="Times New Roman", size=10, italic=True)


def section(r, text):
    ws.cell(r, 1, text).font = b3.font(True, "1F4E78")
    return r + 1


widths = (10, 14, 14, 14, 16, 52, 24, 18, 18, 18, 18, 56)
r = section(4, "A. Tổng hợp theo năm")
data = []
for y in YEARS:
    n = 6 + len(data)
    data.append([y, None, None, None, None, "Nhập kho (XNT) so TK 152 và sổ mua hàng",
                 sum(v["gt"] for key, v in stock.items() if key[0] == y), so_cai[y]["152"]["cs"][0],
                 sum(r_["gt"] - r_["ck"] for r_ in pur if r_["nam"] == y and r_["ma"] in codes and "152" in (r_["tk"] or "")),
                 sum(r_["gt"] for r_ in direct if r_["nam"] == y), f"=G{n}-I{n}",
                 f"{len([1 for key, v in stock.items() if key[0] == y and v['sl']])} mã có nhập; "
                 f"{len([x for x in items if x['nam'] == y])} mã lệch số lượng hoặc giá trị với sổ mua hàng"])
r = b3.table(ws, r, ["Năm", "", "", "", "", "Chỉ tiêu", "Nhập kho theo XNT", "Phát sinh Nợ TK 152", "Mua hàng ghi 152",
                     "Mua mã vật tư không qua kho", "XNT - mua ghi 152", "Ghi chú"], data, widths, money=(7, 8, 9, 10, 11))

r = section(r + 1, "B. Mua mã vật tư nhưng ghi thẳng chi phí, giá vốn, XDCB (không qua kho)")
group = defaultdict(list)
for x in direct:
    group[(x["nam"], x["ngay"], x["ct"], x["so"], x["mst"], x["ten"], x["tk"])].append(x)
data = [[key[0], key[1], key[2], key[3], key[4], key[5], key[6], sum(x["gt"] for x in v), len(v), None, None,
         "; ".join(dict.fromkeys(x["hang"][:40] for x in v))[:160]] for key, v in group.items()]
data.sort(key=lambda d: -d[7])
first = r + 1
r = b3.table(ws, r, ["Năm", "Ngày ghi", "Chứng từ", "Số HĐ", "MST", "Người bán", "TK ghi Nợ", "Giá trị", "Số dòng hàng", "", "", "Mặt hàng"],
             data, widths, money=(8,))
dates_b = range(first, first + len(data))

r = section(r + 1, "C. Hóa đơn trên sổ mua hàng cần xem khi đối chiếu HĐĐT và bảng kê")
data = [[v[0], v[2], v[3], v[1], v[4], v[5], v[6], v[7], v[9], v[10], None, v[11]] for v in invs]
first = r + 1
for i, d in enumerate(data):
    n = first + i
    d[10] = f'=IF(I{n}="","",H{n}-I{n})'
r = b3.table(ws, r, ["Năm", "Ngày HĐ trên sổ", "Ngày ghi nhập", "Số HĐ", "MST", "Người bán", "Chứng từ", "Giá trị trên sổ", "Theo HĐĐT",
                     "Theo bảng kê", "Sổ - HĐĐT", "Dấu hiệu"], data, widths, money=(8, 9, 10, 11))
dates_c = range(first, first + len(data))
for n in dates_c:
    v = ws.cell(n, 12).value or ""
    if ("trước ngày" in v and (ws.cell(n, 8).value or 0) >= 1e8) or "Số hoặc ngày" in v:
        ws.cell(n, 12).fill = PatternFill("solid", fgColor="FCE4D6")

r = section(r + 1, "D. Cùng mã hàng, cùng đơn vị tính nhưng đơn giá mua chênh từ 1,5 lần (tổng mua từ 20 triệu)")
data = [[x[0], x[1], x[3], x[4], None, x[2], None, x[5], x[7], x[10], None, f"Thấp nhất: {x[6][:45]} | Cao nhất: {x[8][:45]}"] for x in spread]
first = r + 1
for i, d in enumerate(data):
    n = first + i
    d[10] = f"=I{n}/H{n}"
r = b3.table(ws, r, ["Năm", "Mã hàng", "ĐVT", "Số lần mua", "", "Tên hàng", "", "Đơn giá thấp nhất", "Đơn giá cao nhất", "Tổng giá trị mua",
                     "Chênh (lần)", "Người bán"], data, widths, money=(8, 9, 10))
spread_rows = range(first, first + len(data))
ws.cell(r, 1, "Đơn giá chênh lớn có thể do cùng mã dùng cho quy cách hoặc đóng gói khác nhau (ví dụ cuộn và mét); cần xem hóa đơn gốc. Chênh từ vài chục lần trở lên thường do ghi số lượng 1 cho cả lô, làm sai số lượng tồn kho.").font = NOTE

for c, w in zip("ABCDEFGHIJKL", widths):
    ws.column_dimensions[c].width = w
for row in ws.iter_rows(min_row=5):
    ws.row_dimensions[row[0].row].height = None
    for c in row:
        head_like = str(c.value or "").startswith(("A. ", "B. ", "C. ", "D. ", "Đơn giá chênh"))
        c.alignment = Alignment(wrap_text=not head_like, vertical="top", horizontal=c.alignment.horizontal)
        if hasattr(c.value, "year"):
            c.number_format = "dd/mm/yyyy"
        elif isinstance(c.value, str) and c.value.startswith("="):
            c.number_format = "#,##0"
for n in spread_rows:
    ws.cell(n, 11).number_format = "0.0"
    ws.cell(n, 4).number_format = "#,##0"
for n in list(dates_b) + list(dates_c):
    ws.cell(n, 4 if n in dates_b else 4).number_format = "@"
    ws.cell(n, 5).number_format = "@"
ws.freeze_panes = "A4"
ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 8
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
wb.save(KQ22)
print("ghi", SHEET, "| B", len(group), "| C", len(invs), "| D", len(spread))
