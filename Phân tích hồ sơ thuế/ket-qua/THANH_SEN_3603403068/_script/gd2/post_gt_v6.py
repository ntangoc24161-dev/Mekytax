"""1) Cập nhật KQ1.3 theo dữ liệu mới và trạng thái KQ3 v5.
2) File giải trình v5: thêm ngày bắt đầu hoạt động, số tháng (sheet 2) và ngày HĐ (sheet 7)."""
import datetime as dt
import re
import shutil
from collections import Counter, defaultdict
from copy import copy
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as L
import build_kq22 as k
import build_kq3 as b3
import kq3_data as K
import danhba
import ncc_status as st

SCR = Path(__file__).parent
KQ13 = k.OUT / "KQ1.3_Danh_gia_ho_so_3603403068_2024-2025_v2.xlsx"
KQ3 = k.OUT / "KQ3_Ket_luan_danh_gia_3603403068_2024-2025_v5.xlsx"
GT = k.OUT / "KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v6.xlsx"
TODAY = dt.date.today()
with open(GT, 'r+b'):
    pass
# ---------- sheet 2: trạng thái NCC ----------
book = {}
for _, lines in danhba.sheets():
    head_ = lines[1]
    col = {v: c for c, v in head_.items()}
    for r in lines[2:]:
        mst = st.dig(r.get(col["Mã số thuế"], ""))
        book.setdefault(mst, (r.get(col["Ngày bắt đầu kinh doanh"], ""), r.get(col["Ngày cấp giấy chứng nhận ĐKKD"], "")))
SNAP = dt.date(2026, 11, 25)


def months(a_, b_):
    return (b_.year - a_.year) * 12 + (b_.month - a_.month) - (1 if b_.day < a_.day else 0)


sup, _, _ = st.compute()
odd = sorted((x for x in sup.values() if x["status"] and x["status"] != st.ACTIVE), key=lambda x: -x["gt"])
data, missing = [], 0
for x in odd:
    start_s, reg_s = book.get(x["mst"], ("", ""))
    start = st.day(start_s) or st.day(reg_s)
    src = "Ngày bắt đầu kinh doanh" if st.day(start_s) else ("Ngày cấp ĐKKD" if start else "Danh bạ không ghi")
    end = x["eff"] or SNAP
    n = months(start, end) if start else None
    missing += start is None
    data.append([x["mst"], x["ten"], x["status"], start, src, x["eff"], n, x["gt"], x["thue"], x["n_after"], None])
g = openpyxl.load_workbook(GT)
ws = g["2_NCC_DKKD_bat_thuong"]
ws.delete_rows(4, ws.max_row)
ws["A2"] = ("Danh bạ trạng thái NNT thư mục 3.2 (25/11/2026). Số tháng hoạt động tính từ ngày bắt đầu đến ngày đổi trạng thái "
            "(không có ngày đổi thì tính đến 25/11/2026), chỉ tính tháng tròn.")
ws["A2"].font = Font(name="Times New Roman", size=10, italic=True)
b3.table(ws, 4, ["MST", "Tên nhà cung cấp", "Trạng thái", "Ngày bắt đầu hoạt động", "Nguồn ngày bắt đầu", "Ngày đổi trạng thái",
                 "Tổng thời gian hoạt động (tháng)", "Giá trị mua 2024-2025", "Thuế GTGT", "Số HĐ lập từ ngày đổi", "Giải trình của NNT"],
         data, (16, 56, 52, 15, 24, 15, 16, 18, 15, 12, 34), money=(8, 9))
for r in range(5, 5 + len(data)):
    ws.cell(r, 1).number_format = "@"
    ws.cell(r, 7).number_format = "#,##0"

# ---------- sheet 7: thêm ngày HĐ ----------
dd = K.collect()


def key(x, so, mst):
    return (re.sub(r"\D", "", str(x[so])).lstrip("0"), re.sub(r"\D", "", str(x[mst])))


def days(rows_, so, mst):
    out = defaultdict(list)
    for x in rows_:
        v = x["Ngay_HD"]
        v = v.date() if isinstance(v, dt.datetime) else v
        out[key(x, so, mst)].append(v)
    return out


hd, bk = days(dd["inv"]["MUA"], "So_HD", "MST_DoiTac_chuan"), days(dd["bk"]["MUA"], "So_HD", "MST_chuan")
one = lambda lst: None if not lst else lst[0] if len(set(lst)) == 1 else ", ".join(sorted({d_.strftime("%d/%m/%Y") for d_ in lst}))
w7 = g["7_Lech_HDDT_BangKe"]
cut = next(r for r in range(1, w7.max_row + 1) if str(w7.cell(r, 1).value or "").startswith("HĐ cùng số"))
w7.delete_rows(cut, w7.max_row)
w7.cell(cut, 1, "HĐ cùng số, cùng MST nhưng lệch tiền").font = b3.font(True, "1F4E78")
mism = [[kk[0], one(hd.get(kk)), one(bk.get(kk)), kk[1], n_, a_, b_, a_ - b_] for kk, n_, a_, b_ in dd["mism"]]
mism.sort(key=lambda r: str(r[1]))
nxt = b3.table(w7, cut + 1, ["Số HĐ", "Ngày HĐ (HĐĐT)", "Ngày HĐ (bảng kê)", "MST", "Tên", "Theo HĐĐT", "Theo bảng kê", "Chênh"],
               mism, money=(6, 7, 8))
w7.cell(nxt, 1, "Dòng mua vào chỉ có trên bảng kê").font = b3.font(True, "1F4E78")
only = [[x["So_HD"], x["Ngay_HD"], x["MST_chuan"], x["Ten_DoiTac"], K.f(x["GT_chua_thue"]), K.f(x["Thue_GTGT"])] for x in dd["only_bk"]]
b3.table(w7, nxt + 1, ["Số HĐ", "Ngày HĐ", "MST", "Tên", "Giá trị", "Thuế"], only, money=(5, 6))
for c, w in enumerate((12, 18, 18, 18, 52, 18, 18, 18, 18, 18), 1):
    w7.column_dimensions[L(c)].width = w
for row in w7.iter_rows(min_row=cut + 1):
    for c in row:
        if isinstance(c.value, (dt.date, dt.datetime)):
            c.number_format = "dd/mm/yyyy"
g.save(GT)
print("sheet 2:", len(data), "NCC, thieu ngay bat dau:", missing, "| sheet 7: lech tien", len(mism), "| chi bang ke", len(only))
for r in data[:4]:
    print("  ", r[0], str(r[1])[:34], "bat dau", r[3], "doi", r[5], "so thang", r[6])
