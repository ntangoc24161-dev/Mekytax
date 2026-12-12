"""Đánh giá mặt hàng mua vào - bán ra từ sổ kho TK 156 (AT-NXT 156 theo tháng).

Dùng: python danh_gia_mat_hang_nxt.py <thu_muc_NXT> <file_xlsx_dau_ra> [--rev 2021=6762698643,2022=...]

- <thu_muc_NXT>: thư mục chứa các tệp "AT-NXT 156 ... YYYY ...xls" (hoặc .xls) của công ty.
- Năm lấy từ tên tệp (4 chữ số). Trong tệp, chỉ lấy sheet tháng có hậu tố "-YY" của năm đó
  (loại sheet nhân bản năm trước). Nếu tệp không có hậu tố (ví dụ 2021 đặt "01-21", "02", ...)
  thì lấy toàn bộ sheet tháng.
- Tồn đầu lấy tháng đầu tiên, tồn cuối lấy tháng cuối cùng. Nhập, xuất cộng theo các tháng.
- Doanh thu BCTC truyền qua --rev (lấy từ KQ2.2 của hồ sơ). Năm thiếu tháng ghi cảnh báo, không tính biên.
- Đối chiếu: nhập, xuất, tồn cuối từng năm phải khớp KQ2_Kho_Gia_thanh của KQ2.2.
Cần: xlrd, openpyxl.
"""
import argparse, collections, glob, os, re
import xlrd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

FONT = "Times New Roman"
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")


def num(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def year_of(path):
    m = re.search(r"(20\d{2})", os.path.basename(path))
    return int(m.group(1)) if m else None


def month_sheets(bk, year):
    sheets = [s for s in bk.sheets() if s.nrows >= 50 and s.name[:2].isdigit()]
    suffix = str(year)[2:]
    with_suffix = [s for s in sheets if "-" + suffix in s.name]
    # Sheet nhân bản năm khác có thể lẫn vào; chỉ dùng nhóm hậu tố khi có đủ nhiều tháng
    return with_suffix if len(with_suffix) >= 2 else sheets


def read_year(path, year):
    bk = xlrd.open_workbook(path)
    items = collections.OrderedDict()
    sheets = month_sheets(bk, year)
    for idx, sh in enumerate(sheets):
        for r in range(sh.nrows):
            row = sh.row_values(r)
            if len(row) < 12:
                continue
            code = str(row[1]).strip()
            if not code.startswith("156."):
                continue
            it = items.setdefault(code, dict(ten=str(row[2]).strip(), dvt=str(row[3]).strip(),
                                             dk_tt=0.0, nhap_sl=0.0, nhap_tt=0.0,
                                             xuat_sl=0.0, xuat_tt=0.0, ck_sl=0.0, ck_tt=0.0))
            if idx == 0:
                it["dk_tt"] = num(row[5])
            it["nhap_sl"] += num(row[6]); it["nhap_tt"] += num(row[7])
            it["xuat_sl"] += num(row[8]); it["xuat_tt"] += num(row[9])
            it["ck_sl"] = num(row[10]); it["ck_tt"] = num(row[11])
    return items, [s.name for s in sheets]


def active(items):
    return {k: v for k, v in items.items() if v["nhap_tt"] or v["xuat_tt"] or v["dk_tt"] or v["ck_tt"]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder"); ap.add_argument("out")
    ap.add_argument("--rev", default="", help="Doanh thu BCTC theo năm, dạng 2021=...,2022=...")
    ap.add_argument("--partial", default="", help="Năm thiếu tháng, dạng 2021=Thiếu tháng 08 và 09; cách nhau bằng dấu chấm phẩy")
    a = ap.parse_args()
    rev = {int(k): float(v) for k, v in (p.split("=") for p in a.rev.split(",") if p)}
    partial = {int(k): v for k, v in (p.split("=", 1) for p in a.partial.split(";") if p)}

    files = sorted(glob.glob(os.path.join(a.folder, "*NXT*156*.xls*")) + glob.glob(os.path.join(a.folder, "*NXT 156*.xls*")))
    by_year = {}
    for f in files:
        y = year_of(f)
        if y:
            by_year.setdefault(y, f)
    data = {}
    for y in sorted(by_year):
        items, names = read_year(by_year[y], y)
        data[y] = (items, names)

    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Tong_hop_nam"
    heads = ["Năm", "Số mặt hàng có phát sinh", "Nhập kho (TT)", "Xuất kho - giá vốn (TT)", "Tồn cuối (TT)",
             "Doanh thu BCTC", "Lợi nhuận gộp ước tính", "Biên gộp ước tính (%)",
             "Số mặt hàng nhập nhưng không xuất", "Giá trị nhập không xuất", "Số mặt hàng tồn âm", "Ghi chú dữ liệu"]
    for i, h in enumerate(heads, 1):
        c = ws.cell(row=1, column=i, value=h); c.font = Font(name=FONT, bold=True, color="FFFFFF"); c.fill = HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")
    r = 2
    for y, (items, names) in data.items():
        act = active(items)
        tn = sum(v["nhap_tt"] for v in act.values()); tx = sum(v["xuat_tt"] for v in act.values())
        tc = sum(v["ck_tt"] for v in act.values())
        nkx = [v for v in act.values() if v["nhap_tt"] > 0 and v["xuat_tt"] == 0]
        tam = [v for v in act.values() if v["ck_tt"] < 0 or v["ck_sl"] < 0]
        rv = rev.get(y)
        flag = y in partial
        note = (partial[y] if flag else "Đủ tháng.") + f" Sheet: {', '.join(names)}."
        vals = [y, len(act), round(tn), round(tx), round(tc), rv,
                None if (flag or rv is None) else round(rv - tx),
                None if (flag or rv is None) else (rv - tx) / rv,
                len(nkx), round(sum(v["nhap_tt"] for v in nkx)), len(tam), note]
        for i, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=i, value=v); c.font = Font(name=FONT)
            if i in (3, 4, 5, 6, 7, 10): c.number_format = "#,##0"
            if i == 8: c.number_format = "0.00%"
        r += 1
    for i, w in enumerate([8, 14, 18, 20, 18, 18, 20, 14, 16, 18, 14, 70], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    for y, (items, _) in data.items():
        ws = wb.create_sheet(f"Mat_hang_{y}")
        act = active(items)
        tx = sum(v["xuat_tt"] for v in act.values())
        heads = ["Mã hàng", "Tên mặt hàng", "ĐVT", "Tồn đầu kỳ (TT)", "Nhập SL", "Nhập (TT)", "Xuất SL",
                 "Xuất - giá vốn (TT)", "Tỷ trọng giá vốn", "Tồn cuối SL", "Tồn cuối (TT)", "Ghi chú"]
        for i, h in enumerate(heads, 1):
            c = ws.cell(row=1, column=i, value=h); c.font = Font(name=FONT, bold=True, color="FFFFFF"); c.fill = HEAD_FILL
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, (code, v) in enumerate(sorted(act.items(), key=lambda kv: -kv[1]["xuat_tt"]), 2):
            note = []
            if v["ck_tt"] < 0 or v["ck_sl"] < 0: note.append("Tồn âm: xuất trước nhập, cần đối chiếu")
            if v["nhap_tt"] > 0 and v["xuat_tt"] == 0: note.append("Nhập nhưng không xuất trong năm")
            if v["xuat_tt"] > 0 and v["nhap_tt"] == 0 and v["ck_tt"] > 0: note.append("Xuất không có nhập, còn tồn")
            vals = [code, v["ten"], v["dvt"], round(v["dk_tt"]), round(v["nhap_sl"], 2), round(v["nhap_tt"]),
                    round(v["xuat_sl"], 2), round(v["xuat_tt"]), (v["xuat_tt"] / tx) if tx else 0,
                    round(v["ck_sl"], 2), round(v["ck_tt"]), "; ".join(note)]
            for j, x in enumerate(vals, 1):
                c = ws.cell(row=i, column=j, value=x); c.font = Font(name=FONT)
                if j in (4, 6, 8, 11): c.number_format = "#,##0"
                if j == 9: c.number_format = "0.00%"
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = f"A1:L{len(act) + 1}"
        for i, w in enumerate([12, 42, 8, 16, 12, 16, 12, 18, 14, 14, 16, 44], 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(a.out)
    for y, (items, names) in data.items():
        act = active(items)
        print(y, "mặt hàng", len(act), "nhập", round(sum(v["nhap_tt"] for v in act.values())),
              "xuất", round(sum(v["xuat_tt"] for v in act.values())), "tồn", round(sum(v["ck_tt"] for v in act.values())))
    print("saved", a.out)


if __name__ == "__main__":
    main()
