"""Thêm bảng nhà cung cấp theo trạng thái đăng ký thuế vào KQ2_NCC_mua_vao và sheet 1_NCC_F0_CanhBao."""
import shutil
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
import build_kq22 as k
import ncc_status as st

SCR = Path(__file__).parent
KQ21 = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
KQG = k.OUT / "KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v7.xlsx"
THIN = Side(style="thin", color="A6A6A6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NAVY, SEC, TOT = "1F4E78", "D9E1F2", "FFF2CC"
MARK = "TRẠNG THÁI ĐĂNG KÝ THUẾ CỦA NHÀ CUNG CẤP"

for p in (KQG,):
    with open(p, "r+b"):
        pass
sup, book, _ = st.compute()
bad = [s for s in sup.values() if s["status"] and not st.is_excluded(s["status"])]
statuses = sorted({s["status"] for s in bad}, key=lambda t: -sum(s["gt"] for s in bad if s["status"] == t))
excl = [s for s in sup.values() if s["status"] and s["status"] != st.ACTIVE and st.is_excluded(s["status"])]
missing = [s for s in sup.values() if not s["status"]]
order = sorted(bad, key=lambda s: (statuses.index(s["status"]), -s["gt"]))
after = sum(s["n_after"] for s in bad + excl)


def cell(ws, r, c, v, bold=False, color="000000", fill=None, fmt=None, wrap=False, border=True, italic=False, align=None):
    x = ws.cell(r, c)
    x.value = v
    x.font = Font(name="Times New Roman", size=10, bold=bold, color=color, italic=italic)
    x.alignment = Alignment(wrap_text=wrap, vertical="center", horizontal=align)
    x.border = BORDER if border else Border()
    x.fill = PatternFill("solid", fgColor=fill) if fill else PatternFill()
    x.number_format = fmt or "General"
    return x


def head(ws, r, c, v):
    return cell(ws, r, c, v, True, "FFFFFF", NAVY, wrap=True, align="center")


def build(ws, number):
    assert not any(MARK in str(ws.cell(i, 1).value or "") for i in range(1, ws.max_row + 1)), "đã có bảng trạng thái"
    r = ws.max_row + 2
    ncol = 8 + 2 * len(statuses)
    for c in range(1, ncol + 1):
        cell(ws, r, c, f"{number}{MARK} (khác 'đang hoạt động' và 'ngừng hoạt động đã hoàn thành thủ tục')" if c == 1 else None,
             True, NAVY, SEC, border=False)
    cell(ws, r + 1, 1, "Nguồn: Danh bạ trạng thái NNT trong thư mục 3.2 (tệp ngày 25/11/2026) - trạng thái tại thời điểm tải danh bạ, "
                       "không phải tại ngày lập hóa đơn. Giá trị là mua vào 2024-2025 (HĐĐT hợp bảng kê).", italic=True, border=False)

    # ---- A. tổng hợp theo trạng thái ----
    r += 2
    cell(ws, r, 1, "A. Tổng hợp theo trạng thái", True, NAVY, border=False)
    r += 1
    for c, h in enumerate(["STT", "Trạng thái", "Tên trạng thái đầy đủ", "Số NCC", "Mua 2024", "Mua 2025", "Tổng giá trị mua chưa thuế", "Thuế GTGT"], 1):
        head(ws, r, c, h)
    ws.row_dimensions[r].height = 30
    first = r + 1
    for i, name in enumerate(statuses, 1):
        r += 1
        group = [s for s in bad if s["status"] == name]
        vals = [i, f"Trạng thái {i}", name, len(group), sum(s["y2024"] for s in group), sum(s["y2025"] for s in group),
                f"=E{r}+F{r}", sum(s["thue"] for s in group)]
        for c, v in enumerate(vals, 1):
            cell(ws, r, c, v, fmt="#,##0" if c >= 4 else None, wrap=c == 3)
        ws.row_dimensions[r].height = 28
    last = r
    r += 1
    cell(ws, r, 1, None, fill=TOT)
    cell(ws, r, 2, "Tổng các trạng thái", True, fill=TOT)
    cell(ws, r, 3, None, fill=TOT)
    for c in range(4, 9):
        cell(ws, r, c, f"=SUM({L(c)}{first}:{L(c)}{last})", True, fill=TOT, fmt="#,##0")

    # ---- B. chi tiết ----
    r += 2
    cell(ws, r, 1, "B. Chi tiết mã số thuế, tên công ty theo từng trạng thái (mỗi trạng thái hai cột: giá trị mua chưa thuế và thuế GTGT)",
         True, NAVY, border=False)
    r += 1
    top = r
    for c, h in enumerate(["STT", "MST", "Tên công ty", "Số HĐ", "Ngày đổi trạng thái", "Số HĐ lập từ ngày đó"], 1):
        head(ws, r, c, h)
        head(ws, r + 1, c, None)
        ws.merge_cells(start_row=r, start_column=c, end_row=r + 1, end_column=c)
    for i, name in enumerate(statuses):
        c = 7 + 2 * i
        head(ws, r, c, name)
        head(ws, r, c + 1, None)
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 1)
        head(ws, r + 1, c, "Giá trị mua")
        head(ws, r + 1, c + 1, "Thuế GTGT")
    tc = 7 + 2 * len(statuses)
    head(ws, r, tc, "Tổng các trạng thái")
    head(ws, r, tc + 1, None)
    ws.merge_cells(start_row=r, start_column=tc, end_row=r, end_column=tc + 1)
    head(ws, r + 1, tc, "Giá trị mua")
    head(ws, r + 1, tc + 1, "Thuế GTGT")
    ws.row_dimensions[top].height = 44
    r += 1
    first = r + 1
    for i, s in enumerate(order, 1):
        r += 1
        vals = [i, s["mst"], s["ten"], s["n"], s["eff"], s["n_after"]]
        for c, v in enumerate(vals, 1):
            cell(ws, r, c, v, fmt="@" if c == 2 else "dd/mm/yyyy" if c == 5 else "#,##0" if c in (4, 6) else None)
        for j, name in enumerate(statuses):
            c = 7 + 2 * j
            mine = s["status"] == name
            cell(ws, r, c, s["gt"] if mine else None, fmt="#,##0", fill="FCE4D6" if mine else None)
            cell(ws, r, c + 1, s["thue"] if mine else None, fmt="#,##0", fill="FCE4D6" if mine else None)
        cell(ws, r, tc, "=" + "+".join(f"N({L(7 + 2 * j)}{r})" for j in range(len(statuses))), True, fmt="#,##0")
        cell(ws, r, tc + 1, "=" + "+".join(f"N({L(8 + 2 * j)}{r})" for j in range(len(statuses))), True, fmt="#,##0")
    last = r
    r += 1
    for c in range(1, tc + 2):
        cell(ws, r, c, None, fill=TOT)
    cell(ws, r, 3, "Tổng cộng", True, fill=TOT)
    for c in [4, 6] + list(range(7, tc + 2)):
        cell(ws, r, c, f"=SUM({L(c)}{first}:{L(c)}{last})", True, fill=TOT, fmt="#,##0")

    notes = [
        f"Không tính vào bảng: {len(excl)} nhà cung cấp ở trạng thái ngừng hoạt động và đã hoàn thành thủ tục chấm dứt hiệu lực MST "
        f"(mua {sum(s['gt'] for s in excl):,.0f}).".replace(",", "."),
        f"Không có trong danh bạ: {len(missing)} đối tượng (mua {sum(s['gt'] for s in missing):,.0f}), chưa biết trạng thái.".replace(",", "."),
        f"Hóa đơn lập từ ngày đổi trạng thái trở đi (kể cả nhóm không tính vào bảng): {after}."
        + (" Chưa thấy dấu hiệu hóa đơn lập sau khi nhà cung cấp đổi trạng thái." if not after else " Cần xem các hóa đơn này."),
    ]
    for t in notes:
        r += 1
        cell(ws, r, 1, t, italic=True, border=False)
    return ws


for path, sheet, number in ((KQG, "1_NCC_F0_CanhBao", ""),):
    shutil.copy2(path, SCR / (path.stem[:20] + "_truoc_trang_thai.xlsx"))
    wb = openpyxl.load_workbook(path)
    ws = build(wb[sheet], number)
    if path == KQG:
        for c, w in enumerate((7, 18, 52, 10, 16, 16, 20, 16) + (16,) * (2 * len(statuses) - 2), 1):
            ws.column_dimensions[L(c)].width = max(ws.column_dimensions[L(c)].width or 0, w)
    else:
        for c in range(14, 9 + 2 * len(statuses)):
            ws.column_dimensions[L(c)].width = max(ws.column_dimensions[L(c)].width or 0, 17)
        for c in (11, 12):
            ws.column_dimensions[L(c)].width = max(ws.column_dimensions[L(c)].width or 0, 17)
        ws.column_dimensions["J"].width = max(ws.column_dimensions["J"].width or 0, 15)
    wb.save(path)

print("trang thai:", len(statuses), "| NCC:", len(order), "| gia tri:", f"{sum(s['gt'] for s in order):,.0f}",
      "| thue:", f"{sum(s['thue'] for s in order):,.0f}", "| HD sau ngay doi trang thai:", after)
