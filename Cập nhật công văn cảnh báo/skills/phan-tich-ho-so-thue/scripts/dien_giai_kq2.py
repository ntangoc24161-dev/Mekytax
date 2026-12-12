"""Diễn giải, nhận xét, nội dung cần kiểm tra cho KQ2.1, KQ2.2. Nội dung chung ở references/dien-giai-kq2.json.

    python dien_giai_kq2.py mau <tệp mẫu KQ2.x.xlsx>          # thêm sheet hướng dẫn vào tệp mẫu
    python dien_giai_kq2.py ghi <tệp KQ2.x.xlsx> [--nhan-xet nx.json] [--ngay 30/11/2026]

`ghi` thêm khối ở cuối từng sheet SAU KHI đã điền số; chạy lại được. nx.json: {"KQ2.1": {"tên sheet": ["câu", ...]}}.
Sau khi ghi, mở Excel tính lại và lưu. Chỉ ghi chữ ở cột A, không đổi số liệu.
"""
import argparse
import json
import math
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

TIEU_DE = "DIỄN GIẢI, NHẬN XÉT VÀ NỘI DUNG CẦN KIỂM TRA"
SHEET_HD = "HD_Dien_giai_KiemTra"
NOI_DUNG = Path(__file__).resolve().parents[1] / "references" / "dien-giai-kq2.json"
CHUA = "(Chưa viết nhận xét cho hồ sơ này. Chỉ nêu số lấy từ sheet, phân biệt với kết luận.)"
CANH = Side(style="thin", color="BFBFBF")


def loai(path):
    m = re.search(r"KQ2\.([12])", Path(path).name)
    if not m:
        raise SystemExit("Tên tệp phải chứa KQ2.1 hoặc KQ2.2")
    return "KQ2." + m[1]


def o_chu(ws, r, text, rong, cot_cuoi, dam=False, mau="000000", nen=None, co=10, nghieng=False):
    o = ws.cell(r, 1, text)
    o.font = Font(name="Times New Roman", size=co, bold=dam, italic=nghieng, color=mau)
    o.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
    o.border = Border(left=CANH, right=CANH, top=CANH, bottom=CANH)
    if nen:
        o.fill = PatternFill("solid", fgColor=nen)
    if cot_cuoi > 1:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cot_cuoi)
    ws.row_dimensions[r].height = 15 * max(1, math.ceil(len(text) / max(rong * 1.05, 20))) + 3
    return r + 1


def khoi(ws, r, rong, cot_cuoi, nd, nhan_xet, tieu_de, luu_y):
    r = o_chu(ws, r, tieu_de, rong, cot_cuoi, True, "FFFFFF", "1F4E78", 11)
    if luu_y:
        r = o_chu(ws, r, luu_y, rong, cot_cuoi, nghieng=True, mau="595959")
    for ten, muc, nen in (("A. Diễn giải cách đọc", nd["dien_giai"], "DDEBF7"),
                          ("B. Nhận xét", nhan_xet, "E2EFDA"),
                          ("C. Nội dung cần kiểm tra", nd["can_kiem"], "FFF2CC")):
        r = o_chu(ws, r, ten, rong, cot_cuoi, True, nen=nen)
        for i, t in enumerate(muc, 1):
            r = o_chu(ws, r, f"{i}. {t}", rong, cot_cuoi)
    return r


def xoa_khoi_cu(ws):
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == TIEU_DE:
            for m in [m for m in ws.merged_cells.ranges if m.min_row >= r]:
                ws.unmerge_cells(str(m))
            ws.delete_rows(r, ws.max_row - r + 1)
            return


def be_rong(ws):
    rong, cuoi = 0.0, 1
    for c in range(1, ws.max_column + 1):
        w = ws.column_dimensions[L(c)].width or 9
        if rong >= 100 and rong + w > 135:
            break
        rong, cuoi = rong + w, c
    return rong, cuoi


def them_vao_sheet(wb, noi_dung, nhan_xet=None, ngay=""):
    luu_y = f"Nhận xét hỗ trợ lập ngày {ngay or '...'}, chưa phải kết luận. Số liệu sheet thay đổi thì phải rà lại phần chữ này."
    da = []
    for ten, nd in noi_dung.items():
        if ten not in wb.sheetnames:
            continue
        ws = wb[ten]
        xoa_khoi_cu(ws)
        cuoi_chu = max((c.row for row in ws.iter_rows() for c in row if c.value not in (None, "")), default=0)
        rong, cot = be_rong(ws)
        khoi(ws, cuoi_chu + 2, rong, cot, nd, (nhan_xet or {}).get(ten) or [CHUA], TIEU_DE, luu_y)
        da.append(ten)
    return da


def them_sheet_huong_dan(wb, noi_dung):
    if SHEET_HD in wb.sheetnames:
        del wb[SHEET_HD]
    ws = wb.create_sheet(SHEET_HD)
    ws.column_dimensions["A"].width = 130
    r = o_chu(ws, 1, "HƯỚNG DẪN DIỄN GIẢI VÀ KIỂM TRA TỪNG SHEET", 130, 1, True, "FFFFFF", "1F4E78", 12)
    r = o_chu(ws, r, "Sau khi điền số, chạy scripts/dien_giai_kq2.py ghi để đặt khối này ở cuối từng sheet, kèm nhận xét riêng của hồ sơ.", 130, 1, nghieng=True)
    for ten, nd in noi_dung.items():
        if ten in wb.sheetnames:
            r = khoi(ws, r + 1, 130, 1, nd, [CHUA], f"SHEET {ten}", "")
    return ws


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("lenh", choices=["mau", "ghi"])
    ap.add_argument("tep")
    ap.add_argument("--nhan-xet")
    ap.add_argument("--ngay", default="")
    a = ap.parse_args(argv)
    k = loai(a.tep)
    nd = json.loads(NOI_DUNG.read_text(encoding="utf-8"))[k]
    wb = openpyxl.load_workbook(a.tep)
    if a.lenh == "mau":
        them_sheet_huong_dan(wb, nd)
        print("thêm sheet", SHEET_HD)
    else:
        nx = json.loads(Path(a.nhan_xet).read_text(encoding="utf-8-sig")).get(k, {}) if a.nhan_xet else {}
        la = set(nx) - set(wb.sheetnames)
        if la:
            raise SystemExit(f"nhận xét cho sheet không có: {sorted(la)}")
        print("ghi", len(them_vao_sheet(wb, nd, nx, a.ngay)), "sheet")
    wb.save(a.tep)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
