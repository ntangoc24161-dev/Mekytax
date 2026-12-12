"""Thêm bảng tính đơn giá theo từng xe vào bản gửi công ty giải trình (công ty kinh doanh vận tải, cho thuê xe).

    python them_bang_don_gia_xe.py <bản gửi.xlsx> --ra <tệp mới.xlsx> [--ghi-chu "số liệu của công ty cần đối chiếu"]

Cột theo mẫu references/mau/bang_tinh_don_gia_xe_van_tai.xls (tổng chi phí chưa gồm khấu hao, chỉ ghi số tháng khấu hao).
Không điền số liệu thay công ty. Thêm sheet G_Don_gia_xe và một câu trong sheet Danh_muc_cau_hoi.
"""
import argparse
import copy
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SHEET = "G_Don_gia_xe"
COT = (("STT", None, 6), ("Biển số xe", "1", 14), ("Tài xế", "2", 20), ("Tên xe", None, 18), ("Trọng tải, số chỗ", "3", 11),
       ("Tuyến đường đi từ đâu đến đâu", "4", 30), ("Số km đầu", "5", 11), ("Số km cuối", "6", 11), ("Tổng km chạy", "7", 11),
       ("Định mức xăng dầu (lít/100 km)", "8", 14), ("Chi phí nhiên liệu", "9", 15), ("Chi phí cầu đường", "10", 14),
       ("Sửa chữa, bảo dưỡng", "11", 14), ("Lương, công tác phí", "12", 14), ("Tổng chi phí", "13 = 9+10+11+12", 16),
       ("Đơn giá (đồng/km)", "14 = 13/7", 13), ("Số tháng khấu hao", None, 10))
F = "Times New Roman"


def them(vao, ra, ghi_chu="", so_dong=60):
    wb = openpyxl.load_workbook(vao)
    if SHEET in wb.sheetnames:
        raise SystemExit(f"Tệp đã có sheet {SHEET}")
    dm = wb["Danh_muc_cau_hoi"]
    cau = [r for r in range(1, dm.max_row + 1) if str(dm.cell(r, 1).value or "").strip().isdigit()]
    so, cuoi = max(int(dm.cell(r, 1).value) for r in cau) + 1, cau[-1]
    ws = wb.create_sheet(SHEET)
    canh = Side(style="thin")
    vien = Border(left=canh, right=canh, top=canh, bottom=canh)
    dau = ["BẢNG TÍNH ĐƠN GIÁ THEO TỪNG XE", f"PHẦN 1 - CÂU {so}. Công ty lập theo từng xe, từng tuyến cho mỗi tháng của kỳ giải trình.",
           "Kỳ tính (tháng/năm): ............  Giá nhiên liệu áp dụng (đồng/lít): ............",
           "Kèm theo: danh sách xe và giấy đăng ký, hợp đồng thuê xe, định mức nhiên liệu, lệnh điều xe, nhật trình hoặc dữ liệu định vị, hóa đơn nhiên liệu."]
    for v in dau:
        ws.append([v])
    ws.append([c[1] for c in COT])
    ws.append([c[0] for c in COT])
    for i in range(1, so_dong + 1):
        r = ws.max_row + 1
        ws.append([i, None, None, None, None, None, None, None, f'=IF(COUNT(G{r}:H{r})=2,H{r}-G{r},"")', None, None, None, None, None,
                   f'=IF(COUNT(K{r}:N{r})=0,"",SUM(K{r}:N{r}))', f'=IF(AND(N(I{r})>0,N(O{r})>0),O{r}/I{r},"")', None])
    n = ws.max_row
    ws.append([None, "Cộng", None, None, None, None, None, None, f"=SUM(I7:I{n})", None] + [f"=SUM({c}7:{c}{n})" for c in "KLMNO"] +
              [f'=IF(N(I{n + 1})>0,O{n + 1}/I{n + 1},"")', None])
    for row in ws.iter_rows(max_col=len(COT)):
        for c in row:
            c.font = Font(name=F, size=12, bold=c.row in (1, 2, 6, n + 1))
            if c.row >= 5:
                c.border, c.alignment = vien, Alignment(wrap_text=True, vertical="top", horizontal="center" if c.row < 7 else None)
                if c.row >= 7 and c.column >= 7 and c.column != 10:
                    c.number_format = "#,##0"
            if c.row == 6:
                c.fill = PatternFill("solid", fgColor="D9E1F2")
    for i, c in enumerate(COT):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = c[2]
    ws.freeze_panes, ws.print_title_rows = "C7", "5:6"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 8  # A3
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    r = cuoi + 1
    dm.insert_rows(r)
    nd = ("Lập bảng tính đơn giá theo từng xe, từng tuyến (sheet G_Don_gia_xe); giải trình lượng nhiên liệu mua vào so với số km chạy, định mức và doanh thu."
          + (f" {ghi_chu}" if ghi_chu else ""))
    gia = [str(so), "Giá vốn và chi phí", nd, "Xem chi tiết", "Theo bảng công ty lập",
           "Danh sách xe, định mức nhiên liệu, lệnh điều xe, nhật trình, dữ liệu định vị, hóa đơn xăng dầu, bảng lương lái xe", f"G - câu {so}"]
    for j in range(1, dm.max_column + 1):
        o = dm.cell(r, j)
        o._style = copy.copy(dm.cell(cuoi, j)._style)
        o.value = gia[j - 1] if j <= len(gia) else None
    dm.row_dimensions[r].height = max(dm.row_dimensions[cuoi].height or 0, 80)
    wb.save(ra)
    return so


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("vao")
    ap.add_argument("--ra", required=True)
    ap.add_argument("--ghi-chu", default="")
    a = ap.parse_args()
    print(f"Đã thêm {SHEET}, câu {them(a.vao, a.ra, a.ghi_chu)}: {a.ra}")
