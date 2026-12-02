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
GT = k.OUT / "KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v5.xlsx"
TODAY = dt.date.today()
for p in (KQ13, GT):
    with open(p, "r+b"):
        pass
shutil.copy2(KQ13, SCR / "KQ1.3_truoc_cap_nhat.xlsx")
shutil.copy2(GT, SCR / "GT_v5_truoc_them_cot.xlsx")

rules = {}
for r in openpyxl.load_workbook(KQ3, read_only=True, data_only=True)["KQ3"].iter_rows(min_row=10, values_only=True):
    if r[3]:
        rules[r[3]] = dict(status=r[14], result=r[15], missing=r[26])
assert len(rules) == 80

# ---------- KQ1.3 ----------
wb = openpyxl.load_workbook(KQ13)
s = wb["KQ1_Kiem_ke"]
rows = {s[f"B{r}"].value: r for r in range(10, 24)}


def upd(code, **kw):
    r = rows[code]
    cols = dict(tep="D", ky="G", thieu="H", dong="I", muc="L", lydo="M", tt="N", viec="O", ghi="Q")
    for key, v in kw.items():
        c = s[f"{cols[key]}{r}"]
        c.value = v
        c.alignment = Alignment(wrap_text=True, vertical="top")


upd("IN01", viec="Đã sửa cờ tính vào tổng: chỉ loại HĐ mã 4 (đã bị thay thế) và 6 (đã hủy)",
    lydo="HĐĐT bán ra khớp tờ khai [34] cả 8 quý sau khi sửa cờ")
upd("IN04", lydo="BCTC 2025 có hai bản; cán bộ chỉ định dùng bản công ty ký 15/09/2026",
    ghi="Bản ở dữ liệu cơ quan thuế (31/03/2026) khác giá vốn và tồn kho, cần tra tình trạng nộp")
upd("IN05", tep="05/QTT-TNCN và phụ lục 05-1, 05-2 (XML); 3.3 tra cứu đa nguồn 2024.XLSX, 2025.XLSX", dong=47, muc="Mỏng",
    lydo="Đã bóc 05-1, 05-2 và tra cứu vào KQ2.1 (47 dòng người-năm); thiếu tờ khai quý 05/KK", tt="Đã chuẩn hóa",
    viec="Đối chiếu định danh, thu nhập nhiều nơi, bảo hiểm, khấu trừ", thieu="Tờ khai TNCN quý 2024-2025",
    ghi="Sheet IN05 ở KQ1.1 chỉ có dòng QTT; số liệu người lao động nằm ở KQ2.1 sheet KQ2_TNCN_LD2")
upd("IN07", tep="SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx (F0, F1); Bao_cao_cong_van.xlsx; 3.2 Danh ba NNT.xls", dong=180, muc="Đủ",
    lydo="Đã tra 180 NCC: sheet F0 (mua vào), F0/F1/công an (công ty đang xét), trạng thái ĐKKD (178/180 có trong danh bạ)",
    tt="Đã chuẩn hóa", viec="Kết quả ở KQ2.1 sheet KQ2_NCC_mua_vao, IN07_NCC_CanhBao", thieu=None,
    ghi="Nguyên tắc cán bộ chốt: danh sách mua vào chỉ so sheet F0")
upd("IN14", ghi="Mới nạp thô, chưa chuẩn hóa cột nên LS01, LS02 chưa triển khai")
levels = Counter(s[f"L{r}"].value for r in rows.values())
s["C4"] = " | ".join(f"{n} {levels.get(n, 0)}" for n in ("Đủ", "Mỏng", "Thiếu", "Chưa nhận"))
s["J4"] = "30/11/2026 (tra cứu TNCN đa nguồn)"
s["C6"] = TODAY.strftime("%d/%m/%Y")
s["J6"] = "Một phần"
s["J7"] = "Cập nhật theo dữ liệu bổ sung và KQ3 v5. Mức hồ sơ B giữ nguyên, chưa đánh giá lại."
for ref in ("C4", "J4", "J6", "J7"):
    s[ref].alignment = Alignment(wrap_text=True, vertical="center")

a = wb["KQ1_Kha_nang_phan_tich"]
count = Counter()
label = {"ĐÃ_CHẠY": "Chạy được ngay", "KHÔNG_ĐỦ_DỮ_LIỆU": "Bị chặn", "TREO": "Chạy một phần", "CHƯA_TRIỂN_KHAI": "Chạy được ngay"}
for r in range(10, a.max_row + 1):
    code = a.cell(r, 1).value
    if code not in rules:
        continue
    x = rules[code]
    v = label[x["status"]]
    count[v] += 1
    a.cell(r, 8).value = v
    a.cell(r, 9).value = x["missing"] if x["status"] in ("KHÔNG_ĐỦ_DỮ_LIỆU", "TREO") else None
    codes = sorted(set(re.findall(r"IN\d\d", str(x["missing"] or "")))) if x["status"] in ("KHÔNG_ĐỦ_DỮ_LIỆU", "TREO") else []
    a.cell(r, 10).value = ", ".join(codes) or None
    a.cell(r, 11).value = {"ĐÃ_CHẠY": "Đã chạy ở KQ3 v5", "CHƯA_TRIỂN_KHAI": "Có thể có dữ liệu nhưng chưa lập phép tính",
                           "KHÔNG_ĐỦ_DỮ_LIỆU": "Xem KQ1_De_nghi_bo_sung", "TREO": "Cần bổ sung hoặc phân loại thêm"}[x["status"]]
    for c in (8, 9, 10, 11):
        a.cell(r, c).alignment = Alignment(wrap_text=True, vertical="top")
a["C3"] = count["Chạy được ngay"]
for c in a[3]:
    if isinstance(c.value, str) and "|" in c.value and re.search(r"\d", c.value):
        c.value = f"{count['Chạy một phần']} | {count['Bị chặn']}"
a["C4"] = "v2 (cập nhật)"
a["C5"] = TODAY.strftime("%d/%m/%Y")

d = wb["KQ1_De_nghi_bo_sung"]
head = next(r for r in range(1, d.max_row + 1) if d.cell(r, 1).value == "Ưu tiên")
base = [copy(d.cell(head + 1, c)._style) for c in range(1, 9)]
for r in range(head + 1, d.max_row + 1):
    for c in range(1, 9):
        d.cell(r, c).value = None
items = [
    ("Sao kê ngân hàng 2024-2025 (3 tài khoản) và chứng từ UNC", "IN11", "Công ty / ngân hàng", ["GT16", "TT02", "TT06"]),
    ("Phụ lục giao dịch liên kết (NĐ 132/2020) hoặc xác nhận không có", "IN12", "Công ty", ["LK01", "LK02", "TN14"]),
    ("Định mức vật tư, sản lượng, bảng giá thành, phân nhóm nguyên vật liệu", "IN09", "Công ty", ["KH02", "KH03", "KH05", "KH07"]),
    ("Tờ khai TNCN quý 05/KK-TNCN 2024-2025", "IN05", "Cơ quan thuế", ["LD01"]),
    ("Bảng lương, hợp đồng lao động, chấm công, danh sách BHXH", "IN05", "Công ty", ["LD02", "LD05"]),
    ("Cam kết 02/CK-TNCN và CCCD gốc của người trên phụ lục 05-2", "IN05", "Công ty", ["LD03", "LD04"]),
    ("Bảng kê có ký hiệu hóa đơn và kỳ kê khai", "IN02", "Công ty", ["DQ04", "DQ06"]),
    ("Giấy đăng ký doanh nghiệp (vốn điều lệ đăng ký)", "IN04", "Công ty", ["TN15"]),
    ("Biên bản kiểm kê, phiếu xuất kho cuối 2025, hồ sơ công trình dở dang", "IN09", "Công ty", ["KH06", "TN05"]),
]
for i, (name, inn, src, codes) in enumerate(items, 1):
    r = head + i
    blocked = [c for c in codes if rules[c]["status"] != "ĐÃ_CHẠY"]
    vals = [i, name, inn, src, "Đề nghị công ty cung cấp" if src.startswith("Công ty") else "Khai thác từ ngành thuế",
            len(blocked) if blocked else 0, ", ".join(blocked) if blocked else "Không mở khóa thêm; dùng để làm rõ " + ", ".join(codes),
            "Quy tắc chưa kết luận ở KQ3 v5" if blocked else "Phát hiện ở KQ3 v5 cần chứng từ"]
    for c, v in enumerate(vals, 1):
        x = d.cell(r, c)
        x.value = v
        x._style = copy(base[c - 1])
        x.alignment = Alignment(wrap_text=True, vertical="top")
d["F4"] = TODAY.strftime("%d/%m/%Y") if d["E4"].value == "Ngày chạy" else d["F4"].value
wb.save(KQ13)
print("KQ1.3: muc", dict(levels), "| kha nang", dict(count), "| de nghi", len(items))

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
