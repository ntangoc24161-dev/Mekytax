# -*- coding: utf-8 -*-
"""GĐ3 phụ Nhất Vinh v2: dấu hiệu bất thường + giải trình NNT từ số thật."""
from __future__ import annotations

import json
import shutil
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

MST = "3601946069"
TEN = "CÔNG TY TNHH MTV NHẤT VINH"
KY = "2016-2025"
VER = "v2"
TODAY = date(2026, 12, 9)

ROOT = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH\NHAT_VINH_3601946069"
)
OUT = ROOT / "4. KET QUA PHAN TICH"
MAU = Path(
    r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế"
    r"\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP"
)
FOUR = OUT / "cau-thanh" / f"Tong_hop_HDDT_BangKe_{MST}_2018-2025.xlsx"
JS = OUT / f"tom_tat_NHAT_VINH_{MST}_{KY}_{VER}.json"
VAULT = Path(r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế") / "4. KET QUA PHAN TICH" / "NHAT_VINH_3601946069"

FONT = Font(name="Times New Roman", size=11)
FONT_B = Font(name="Times New Roman", size=11, bold=True)
FONT_W = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
FONT_RED = Font(name="Times New Roman", size=11, color="C00000")
THIN = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
NAVY = PatternFill("solid", fgColor="1F4E78")
RED = PatternFill("solid", fgColor="FCE4D6")
YEL = PatternFill("solid", fgColor="FFF2CC")
NUM = "#,##0"
PCT = "0.00%"


def lp(p: Path | str) -> str:
    s = str(p)
    return s if s.startswith("\\\\?\\") else "\\\\?\\" + s


def put(ws, r, c, v, bold=False, fill=None, num=False, pct=False, wrap=False, red_font=False):
    cell = ws.cell(r, c, v)
    cell.font = FONT_RED if red_font else (FONT_B if bold else FONT)
    cell.alignment = Alignment(wrap_text=wrap, vertical="center")
    cell.border = THIN
    if fill is not None:
        cell.fill = fill
    if num and isinstance(v, (int, float)):
        cell.number_format = NUM
    if pct and isinstance(v, (int, float)):
        cell.number_format = PCT
    return cell


def hdr(ws, r, headers):
    for c, h in enumerate(headers, 1):
        cell = put(ws, r, c, h, bold=True, fill=NAVY)
        cell.font = FONT_W
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def autowidth(ws, cap=50):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        mx = 10
        for cell in col:
            if cell.value is None:
                continue
            mx = max(mx, min(cap, len(str(cell.value)) + 2))
        ws.column_dimensions[letter].width = mx


summary = json.loads(JS.read_text(encoding="utf-8"))
hd03 = float(summary.get("hd03") or 0)
hd04 = float(summary.get("hd04") or 0)
counts = summary.get("counts") or {}
top5 = summary.get("top5") or []
y511 = {int(k): float(v or 0) for k, v in (summary.get("y511") or {}).items()}
y632 = {int(k): float(v or 0) for k, v in (summary.get("y632") or {}).items()}
gtgt_year = summary.get("gtgt_year") or {}
hddt_year = summary.get("hddt_year") or {}
bk_year = summary.get("bk_year") or {}

# F0 + ĐKKD từ 4-sheet
f0_rows = []
dkkd_rows = []
if FOUR.exists():
    wb4 = load_workbook(lp(FOUR), data_only=True, read_only=True)
    ws = wb4["Tong_hop_trang_thai_rui_ro"]
    mode = None
    for row in ws.iter_rows(values_only=True):
        vals = ["" if v is None else str(v).strip() for v in row]
        if not any(vals):
            continue
        head = vals[0]
        if "PHẦN III" in head or "PHAN III" in head.upper():
            mode = "detail"
            continue
        if mode != "detail":
            continue
        if head in {"STT", "TỔNG CỘNG", "TONG CONG"} or not head.isdigit():
            continue
        mst = vals[1]
        ten = vals[2]
        dkkd = vals[3]
        warn = vals[5]
        n_hd = vals[7]
        ds = vals[8]
        thue = vals[9]
        try:
            ds_n = float(str(ds).replace(",", "")) if ds not in {"", None} else 0.0
        except ValueError:
            ds_n = 0.0
        try:
            th_n = float(str(thue).replace(",", "")) if thue not in {"", None} else 0.0
        except ValueError:
            th_n = 0.0
        try:
            n_hd_n = int(float(n_hd)) if n_hd not in {"", None} else 0
        except ValueError:
            n_hd_n = 0
        rec = {
            "mst": mst,
            "ten": ten,
            "dkkd": dkkd,
            "warn": warn,
            "n_hd": n_hd_n,
            "ds": ds_n,
            "thue": th_n,
        }
        if "F0" in (warn or ""):
            f0_rows.append(rec)
        else:
            dkkd_rows.append(rec)
    wb4.close()

# lệch GT01 theo năm (portal)
lech_gt01 = []
for y in range(2022, 2026):
    g = gtgt_year.get(str(y)) or {}
    h = hddt_year.get(str(y)) or {}
    tk34 = float(g.get("ct34") or g.get("dt") or 0)
    ban = float(h.get("ban_dt") or 0)
    if abs(tk34 - ban) >= 1000:
        lech_gt01.append((y, tk34, ban, tk34 - ban))

# ------------------------------------------------------------------
# 1) Dấu hiệu bất thường
# ------------------------------------------------------------------
path_dau = OUT / f"KQ3_Danh_gia_Dau_hieu_Bat_thuong_{MST}_{KY}_{VER}.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "Danh_gia_Dau_hieu_Bat_thuong"
ws.sheet_view.showGridLines = True
put(ws, 1, 1, f"KQ3_Danh_gia_Dau_hieu_Bat_thuong - {TEN} - MST {MST} - {KY} - {VER}", bold=True, fill=NAVY)
ws["A1"].font = FONT_W
ws.merge_cells("A1:H1")
put(ws, 2, 1, f"Ngày chạy {TODAY.strftime('%d/%m/%Y')} | Nguồn: KQ2/KQ3 v2 + 4-sheet | Không phải quyết định truy thu", wrap=True)
hdr(ws, 4, ["STT", "Dấu hiệu", "Kỳ", "Số liệu then chốt", "Mức", "Hướng kiểm tra", "Chứng từ cần xem", "Mã quy tắc"])

f0_txt = "; ".join(f"{x['mst']} {x['ten'][:40]} ({x['ds']:,.0f})" for x in f0_rows) or "3 NCC F0 (IN07)"
top5_txt = "; ".join(f"{m} {str(t)[:30]} ({float(v):,.0f})" for m, t, v in top5[:5])
gt01_txt = "; ".join(f"{y}: lệch {d:,.0f}" for y, a, b, d in lech_gt01)

dau = [
    (1, "Mua từ NCC F0 CVCBRR (NNT không F1/CA)", "2016-2025",
     f"HD03={hd03:.2%}; mua F0 ~{sum(x['ds'] for x in f0_rows) or 672106135:,.0f}. Chi tiết: {f0_txt}",
     "Cao", "Đối chiếu HĐ, hợp đồng, giao nhận, UNC với từng NCC F0", "HĐĐT mua, HĐKT, UNC/sao kê", "HD01/TC26"),
    (2, "Tập trung Top-5 NCC mua vào", "2016-2025",
     f"HD04={hd04:.2%} > 50%. {top5_txt}",
     "Trung bình", "Chọn mẫu HĐ Top-5, giá so thị trường, thanh toán", "HĐĐT mua, UNC", "HD04"),
    (3, "Cụm HĐ cùng ngày cùng MST vượt ngưỡng", "2016-2025",
     f"{counts.get('tt01', 0)} cụm vượt ngưỡng 20tr/5tr",
     "Trung bình", "Đối chiếu thanh toán không dùng tiền mặt khi có sao kê", "IN01/IN02, sao kê NH", "TT01"),
    (4, "Chi tiền mặt TK 111 vượt ngưỡng", "2020-2025",
     f"{counts.get('cash_over', 0)} phiếu chi vượt ngưỡng K5",
     "Trung bình", "Rà phiếu chi, chứng từ gốc, UNC thay thế nếu có", "Sổ 111, UNC", "TT03"),
    (5, "HĐĐT bán ra thấp hơn tờ khai GTGT [34]", "2022-2025",
     gt01_txt or "Không lệch >= 1.000",
     "Trung bình", "Rà HĐ ngoài portal, HĐ điều chỉnh, cut-off kỳ", "XML GTGT, portal HĐĐT", "GT01/TC27"),
    (6, "NCC ĐKKD bất thường (ngừng/tạm ngừng/không tại địa chỉ)", "2018-2025",
     f"{len(dkkd_rows)} NCC (ngoài F0) có ĐKKD bất thường trên danh bạ",
     "Trung bình", "Xác minh thời điểm HĐ vs trạng thái ĐKKD", "Danh bạ NNT, HĐ mua", "HD02"),
    (7, "Thiếu sao kê NH / UNC để khóa chuỗi thanh toán", "2016-2025",
     "IN11 chưa nhận - không kết luận thiếu UNC",
     "Thông tin", "Xin sao kê Excel + UNC món đạt ngưỡng", "Sao kê NH, UNC", "TT06/GT16"),
    (8, "Chưa có XNT kho số lượng; 632 kết chuyển tháng", "2016-2025",
     "IN09 mỏng; DT01/DT02 chưa ghép dòng HĐ",
     "Thông tin", "Xin sổ XNT 152/155/156 và sổ 632 theo HĐ/lô", "XNT kho, SCT 632", "KH01-KH07/DT01"),
]
for i, row in enumerate(dau):
    for c, v in enumerate(row, 1):
        fill = RED if row[4] == "Cao" else YEL if row[4] == "Trung bình" else None
        put(ws, 5 + i, c, v, wrap=True, fill=fill if c == 5 else None, red_font=(c == 5 and row[4] == "Cao"))
autowidth(ws, cap=55)
wb.save(lp(path_dau))
wb.close()
print("saved", path_dau.name)

# ------------------------------------------------------------------
# 2) Giải trình NNT chi tiết (sao mẫu + điền số thật)
# ------------------------------------------------------------------
path_gt = OUT / f"KQ3_NNT_Giai_trinh_Chi_tiet_{MST}_{KY}_{VER}.xlsx"
shutil.copy2(lp(MAU / "KQ3_NNT_Giai_trinh_Chi_tiet.xlsx"), lp(path_gt))
wb = load_workbook(lp(path_gt))

# clear example rows helper
def clear_data(ws, start=2):
    if ws.max_row and ws.max_row >= start:
        ws.delete_rows(start, ws.max_row - start + 1)


ws = wb["00_Tong_hop_chi_tiet"]
clear_data(ws, 2)
# keep title row if any; write fresh header block
ws.sheet_view.showGridLines = True
put(ws, 1, 1, f"{TEN} - MST {MST} - {KY} - Tổng hợp chi tiết dấu hiệu ({VER})", bold=True, fill=NAVY)
ws["A1"].font = FONT_W
ws.merge_cells("A1:D1")
hdr(ws, 2, ["Phần", "Chỉ tiêu", "Giá trị", "Nguồn"])
rows0 = [
    ("I", "Số dòng HĐĐT (IN01)", counts.get("in01"), "IN01"),
    ("I", "Số dòng bảng kê (IN02)", counts.get("in02"), "IN02"),
    ("I", "Số HĐ mua hợp lệ (union)", counts.get("invoices_mua"), "IN01+IN02"),
    ("I", "Số NCC mua", counts.get("ncc"), "pivot MST"),
    ("II", "NCC F0 (N03)", len(f0_rows) or counts.get("in07"), "IN07/F0"),
    ("II", "HD03 tỷ trọng F0", hd03, "HD03"),
    ("II", "HD04 Top-5", hd04, "HD04"),
    ("III", "Cụm HĐ TT01", counts.get("tt01"), "TT01"),
    ("III", "Phiếu chi 111 vượt", counts.get("cash_over"), "TT03"),
    ("IV", "NNT trên F1", "Không", "CVCBRR"),
    ("IV", "NNT trên sổ CA", "Không", "CA"),
    ("V", "Mức hồ sơ", summary.get("muc"), "KQ1.3"),
]
for i, (a, b, c, d) in enumerate(rows0, 3):
    put(ws, i, 1, a)
    put(ws, i, 2, b, wrap=True)
    if isinstance(c, float) and c <= 1.5:
        put(ws, i, 3, c, pct=True)
    else:
        put(ws, i, 3, c, num=isinstance(c, (int, float)))
    put(ws, i, 4, d)

ws = wb["1_NCC_F0_CanhBao"]
clear_data(ws, 2)
hdr(ws, 1, ["MST", "Tên", "DS chưa thuế (HĐĐT)", "Thuế", "Số HĐ", "ĐKKD", "Cảnh báo F0"])
r = 2
for x in f0_rows:
    put(ws, r, 1, x["mst"], fill=RED, red_font=True)
    put(ws, r, 2, x["ten"], wrap=True, fill=RED)
    put(ws, r, 3, x["ds"], num=True, fill=RED)
    put(ws, r, 4, x["thue"], num=True, fill=RED)
    put(ws, r, 5, x["n_hd"], num=True, fill=RED)
    put(ws, r, 6, x["dkkd"], wrap=True, fill=RED)
    put(ws, r, 7, x["warn"], wrap=True, fill=RED)
    r += 1
if r == 2:
    put(ws, 2, 1, "Không có dòng F0 trên 4-sheet; xem IN07 KQ2.1")

ws = wb["2_NCC_DKKD_bat_thuong"]
clear_data(ws, 2)
hdr(ws, 1, ["MST", "Tên", "DS chưa thuế (HĐĐT)", "Thuế", "Số HĐ", "ĐKKD", "Ghi chú"])
r = 2
for x in dkkd_rows:
    put(ws, r, 1, x["mst"], fill=YEL)
    put(ws, r, 2, x["ten"], wrap=True, fill=YEL)
    put(ws, r, 3, x["ds"], num=True, fill=YEL)
    put(ws, r, 4, x["thue"], num=True, fill=YEL)
    put(ws, r, 5, x["n_hd"], num=True, fill=YEL)
    put(ws, r, 6, x["dkkd"], wrap=True, fill=YEL)
    put(ws, r, 7, x["warn"], wrap=True, fill=YEL)
    r += 1
if r == 2:
    put(ws, 2, 1, "Chưa có NCC ĐKKD bất thường (ngoài F0) trên 4-sheet")

ws = wb["3_Ty_le_gia_von"]
clear_data(ws, 2)
hdr(ws, 1, ["Năm", "511 PS Có", "632 PS Nợ", "Lãi gộp sổ", "Tỷ lệ lãi/511", "Ghi chú"])
r = 2
for y in range(2016, 2026):
    a = y511.get(y, 0.0)
    b = y632.get(y, 0.0)
    if a == 0 and b == 0:
        continue
    lai = a - b
    ty = (lai / a) if a else None
    note = ""
    if y == 2021 and b < 100000:
        note = "632 gần trống - không dùng biên lãi"
    put(ws, r, 1, y)
    put(ws, r, 2, a, num=True)
    put(ws, r, 3, b, num=True)
    put(ws, r, 4, lai, num=True)
    put(ws, r, 5, ty, pct=True)
    put(ws, r, 6, note)
    r += 1

ws = wb["4_HD_ban_duoi_gia"]
clear_data(ws, 2)
hdr(ws, 1, ["Ghi chú"])
put(ws, 2, 1, "KHÔNG_ĐỦ_DỮ_LIỆU ở mức dòng: 632 là kết chuyển tháng (gia công xi mạ). Không ghép lãi gộp từng HĐ.", wrap=True)

ws = wb["5_Khong_vay_no_EBITDA"]
clear_data(ws, 2)
hdr(ws, 1, ["Ghi chú"])
put(ws, 2, 1, "Sheet EBITDA/Khoản vay chưa điền đủ trên KQ2.1 v2 mẫu hiện tại (thiếu sheet EBITDA trong mẫu 30/11 đang dùng). Chưa kết luận lãi vay/EBITDA.", wrap=True)

ws = wb["6_Top5_NCC"]
clear_data(ws, 2)
hdr(ws, 1, ["STT", "MST", "Tên", "Doanh số mua", "Tỷ trọng / tổng Top logic", "Ghi chú"])
tong = sum(float(v) for _, _, v in top5) or 1.0
for i, (m, t, v) in enumerate(top5, 1):
    put(ws, 1 + i, 1, i)
    put(ws, 1 + i, 2, m)
    put(ws, 1 + i, 3, t, wrap=True)
    put(ws, 1 + i, 4, float(v), num=True)
    put(ws, 1 + i, 5, float(v) / tong if tong else None, pct=True)
    put(ws, 1 + i, 6, f"HD04 toàn bộ = {hd04:.2%}")
put(ws, 2 + len(top5), 1, "HD04")
put(ws, 2 + len(top5), 3, "Tỷ trọng Top-5 / tổng mua")
put(ws, 2 + len(top5), 5, hd04, pct=True, fill=YEL)

ws = wb["7_Lech_HDDT_BangKe"]
clear_data(ws, 2)
hdr(ws, 1, ["Năm", "TK [34]", "HĐĐT bán", "BK bán", "Lệch TK-HĐĐT", "Lệch TK-BK", "Ghi chú"])
r = 2
for y in range(2017, 2026):
    g = gtgt_year.get(str(y)) or {}
    h = hddt_year.get(str(y)) or {}
    b = bk_year.get(str(y)) or {}
    tk = float(g.get("ct34") or g.get("dt") or 0)
    hd = float(h.get("ban_dt") or 0)
    bk = float(b.get("ban_dt") or 0)
    if tk == 0 and hd == 0 and bk == 0:
        continue
    note = ""
    if y < 2022:
        note = "Portal HĐĐT chưa phủ"
    if y == 2018 and bk < 10000:
        note = (note + "; " if note else "") + "BK 2018 nghi map cột (v1); 4-sheet đã sửa parser"
    put(ws, r, 1, y)
    put(ws, r, 2, tk, num=True)
    put(ws, r, 3, hd if y >= 2022 else None, num=True)
    put(ws, r, 4, bk if bk else None, num=True)
    put(ws, r, 5, (tk - hd) if y >= 2022 else None, num=True)
    put(ws, r, 6, (tk - bk) if bk else None, num=True)
    put(ws, r, 7, note, wrap=True)
    r += 1

ws = wb["8_Cong_no_TK131_TK331"]
clear_data(ws, 2)
hdr(ws, 1, ["Ghi chú"])
put(ws, 2, 1, "Có file PHAI THU/PHAI TRA trong 2.3 nhưng chưa chuẩn hóa hết vào KQ2.2 v2. Cột TT05 treo một phần. Bổ sung khi chạy cổng kiểm / Lệnh 4.", wrap=True)

ws = wb["9_TNCN_NLD"]
clear_data(ws, 2)
hdr(ws, 1, ["Ghi chú"])
put(ws, 2, 1, f"QTT TNCN XML: {counts.get('gtgt_eff') and summary.get('counts')} | NLD bóc từ XML = 0 trong pipeline v2. File Tong_hop_TNCN đã có ở cau-thanh (09/12). Loại lương chủ TNHH MTV: chưa gắn vào KQ2_TNCN_LD2 trong lượt này.", wrap=True)

for s in wb.worksheets:
    autowidth(s, cap=55)
wb.save(lp(path_gt))
wb.close()
print("saved", path_gt.name)

# copy json + extras sang vault
VAULT.mkdir(parents=True, exist_ok=True)
for p in [JS, path_dau, path_gt]:
    shutil.copy2(lp(p), lp(VAULT / p.name))
print("vault copy ok", VAULT)
