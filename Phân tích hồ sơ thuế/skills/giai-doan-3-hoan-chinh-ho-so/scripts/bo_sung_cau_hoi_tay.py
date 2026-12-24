"""Thêm câu hỏi do cán bộ soạn (kèm bảng số liệu) vào bản gửi công ty, tô đỏ, rồi để gop_sheet_ban_gui.py đưa về đúng nhóm.

    python bo_sung_cau_hoi_tay.py <cau_hinh_ho_so.json> --file <cau_hoi_bo_sung.json> --ver t8

Tệp JSON là danh sách câu, mỗi câu:
  {"ma": "GT1", "nhom": "Giá vốn, chi phí và tồn kho", "noi_dung": "...", "so_tien": 123 hoặc "Xem chi tiết",
   "cach_hieu": "...", "chung_tu": "...", "tieu_de": "Tên bảng", "cot": ["Năm", "Chỉ tiêu"], "dong": [[2024, "x"], ...]}
`nhom` phải chứa một trong: "giá trị gia tăng", "doanh thu", "giá vốn", "thanh toán", "lao động" (ngoài ra vào nhóm F).
Số liệu do cán bộ hoặc bước phân tích trước đó tính sẵn, script chỉ trình bày; không tự tính gì.
Đọc bản gửi hiện hành theo `tep_ket_qua.kq3_ban_gui`, ghi bản mới `_<ver>` (không ghi đè) và cập nhật cấu hình.
Chạy tiếp: gop_sheet_ban_gui.py <cau_hinh> --ver v8, rồi doi_chieu_cau_hoi.py.
"""
import argparse
import json
import re
import sys
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, PatternFill

sys.dont_write_bytecode = True
D = Path(__file__).resolve().parent
sys.path.insert(0, str(D))
import bo_sung_nhap_truoc as NT  # noqa: E402

DO, NEN_DO, DAM_DO = NT.DO, NT.NEN_DO, NT.DAM_DO


def them(wb, h_ten, h_mst, q, so_cau):
    dm = wb["Danh_muc_cau_hoi"]
    cuoi = max(r for r in range(4, dm.max_row + 1) if str(dm.cell(r, 1).value or "").isdigit())
    r = cuoi + 1
    ten_sheet = f"G_{q['ma']}"[:31]
    vals = [so_cau, q["nhom"], q["noi_dung"], q["so_tien"], q["cach_hieu"], q["chung_tu"], f"Sheet {ten_sheet}"]
    for c, v in enumerate(vals, 1):
        x = dm.cell(r, c, v)
        mau = dm.cell(cuoi, c)
        x.font = copy(mau.font)
        x.font = x.font.copy(bold=True, color=DO)
        x.alignment, x.border = copy(mau.alignment), copy(mau.border)
        x.fill = PatternFill("solid", fgColor=NEN_DO)
        if c == 4 and isinstance(v, (int, float)):
            x.number_format = "#,##0"
    for c in (8, 9):
        dm.cell(r, c).border = copy(dm.cell(cuoi, c).border)
        dm.cell(r, c).fill = PatternFill("solid", fgColor=NEN_DO)
    dm.cell(r, 7).hyperlink = f"#'{ten_sheet}'!A4"
    dm.row_dimensions[r].height = 15 * max(2, 1 + len(q["noi_dung"]) // 85) + 4
    if ten_sheet in wb.sheetnames:
        del wb[ten_sheet]
    ws = wb.create_sheet(ten_sheet)
    ws.sheet_properties.tabColor = DAM_DO
    NT.o(ws, 1, 1, f"GIẢI TRÌNH BỔ SUNG - CÂU {so_cau}: {q['tieu_de'].upper()}", True, DAM_DO, co=9, khung=False).alignment = Alignment(wrap_text=False)
    NT.o(ws, 2, 1, f"{h_ten} - Mã số thuế {h_mst}. Đề nghị trả lời từng dòng, giữ nguyên cột Mã dòng.", nghieng=True, khung=False).alignment = Alignment(wrap_text=False)
    cot = ["Mã dòng", *q["cot"], "Giải trình của công ty", "Chứng từ kèm theo"]
    for i, t in enumerate(cot, 1):
        NT.o(ws, 4, i, t, True, "FFFFFF", DAM_DO)
    for k, row in enumerate(q["dong"], 1):
        for j, v in enumerate([f"{so_cau}BS.{k}", *row] + [None, None], 1):
            NT.o(ws, 4 + k, j, v, nen="F4CCCC", dang="#,##0" if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) > 9999 else None)
    for i in range(1, len(cot) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 14 if i == 1 else 26 if i <= len(cot) - 2 else 34
    ws.freeze_panes = "B5"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--file", required=True)
    ap.add_argument("--ver", required=True, help="hậu tố tệp trung gian, ví dụ t8; gop_sheet_ban_gui sẽ đổi thành v8")
    a = ap.parse_args(argv)
    p = Path(a.cau_hinh)
    cfg = json.loads(p.read_text(encoding="utf-8-sig"))
    cau = json.loads(Path(a.file).read_text(encoding="utf-8-sig"))
    vao = p.parent / cfg["tep_ket_qua"]["kq3_ban_gui"]
    ra = vao.with_name(re.sub(r"_[vt]\d+$", "", vao.stem) + f"_{a.ver}.xlsx")
    if ra.exists():
        raise SystemExit(f"Đã có tệp: {ra.name}")
    wb = openpyxl.load_workbook(vao)
    so = max(int(wb["Danh_muc_cau_hoi"].cell(r, 1).value) for r in range(4, wb["Danh_muc_cau_hoi"].max_row + 1)
             if str(wb["Danh_muc_cau_hoi"].cell(r, 1).value or "").isdigit())
    ten = mst = ""
    c = cfg
    ten, mst = c.get("ten", ""), c.get("mst", "")
    for q in cau:
        so += 1
        q["ma"] = f"{so}BS"
        them(wb, ten, mst, q, so)
    hd = wb["Huong_dan"]
    ghi = "Nội dung tô đỏ là đề nghị giải trình bổ sung, trả lời chi tiết từng dòng."
    if not any(ghi == hd.cell(i, 1).value for i in range(1, hd.max_row + 1)):
        NT.o(hd, hd.max_row + 2, 1, ghi, True, DAM_DO, khung=False, co=11)
    wb.save(ra)
    cfg["tep_ket_qua"]["kq3_ban_gui"] = ra.name
    p.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"{ra.name} | thêm {len(cau)} câu | tổng {so}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
