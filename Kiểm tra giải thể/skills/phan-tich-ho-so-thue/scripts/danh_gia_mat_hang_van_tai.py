"""Đánh giá mặt hàng mua vào, bán ra của công ty vận tải, cho thuê xe (Lệnh 2).

    python danh_gia_mat_hang_van_tai.py --kq11 <KQ1.1.xlsx> --kq12 <KQ1.2.xlsx> [--nkc 2024=<nhật ký chung>.xlsx ...] --ra <tệp.xlsx>

Tên hàng lấy từ bảng kê (KQ1.2 IN02); năm có nhật ký chung thì lấy diễn giải nhật ký chung. BCTC lấy từ KQ1.1 IN04.
Không có số lượng, đơn giá nên chỉ so theo tiền. Nhóm theo từ khóa: rà lại nhóm "Khác" trước khi nhận xét.
Sau khi xuất, mở Excel tính lại công thức.
"""
import argparse
import collections
import re
import sys
import unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

sys.path.insert(0, str(Path(__file__).parent / "bo_dung"))

NHOM_MUA = (  # khớp trước thắng; so trên chữ đã bỏ dấu
    ("Dầu nhớt, ắc quy", r"nhot|ac ?quy|aquy|aqui|adblue|dau dong co|dau may|dau thuy luc"),
    ("Xăng", r"xang|\bron\b|\ba92\b"),
    ("Dầu diesel", r"diez|dies|dtesel|dau ?do\b|\bdo ?0|dau die|dau di ?zen|dau dien"),
    ("Vay, thuê tài chính", r"tai chinh|lai vay|tra lai|no goc"),
    ("Thuê xe, thuê vận chuyển", r"thue (xe|tai xe)|phi thue xe|phi thue$|van chuyen|\bcuoc (vc|vch)"),
    ("Mua xe", r"mua xe|xe +o ?to|xe toyota|xe ford"),
    ("Sửa chữa, phụ tùng", r"sua|bao duong|phu tung|\blop\b|vo xe|rua xe|bom mo|xam ruot|ruot xe"),
    ("Cầu đường, đỗ xe, đăng kiểm, bảo hiểm", r"duong bo|cau duong|dang kiem|bao hiem|\bbot\b|dung do|do xe|ben bai"),
    ("Ăn uống, tiếp khách", r"\bcom\b|tiep khach|an uong|nha hang|thuc pham"),
    ("Văn phòng, viễn thông, điện nước, phí", r"ftth|truyen hinh|vien thong|internet|dien thoai|tien dien|dien nang|\bnuoc\b|van phong|hoa don dien tu|dinh tuyen|mon bai|phan mem|ngan hang|may |muc in"),
    ("Vật liệu xây dựng", r"\bcat\b|\bda\b|xi mang|gach|\bthep\b|vat lieu"))
NHOM_BAN = (("Bán xe đã qua sử dụng", r"qua su dung|o to con|so khung"), ("Cho thuê xe", r"thue"),
            ("Vận chuyển", r"van chuyen|cuoc|dua ruoc|\bvc\b"), ("Ăn uống, tiếp khách", r"\bcom\b|tiep khach|an uong"))
KHAC = "Khác"
F = "Times New Roman"


def khong_dau(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s).lower().replace("đ", "d")) if not unicodedata.combining(c))


def nhom(ten, chieu):
    t = khong_dau(ten)
    if t in ("", "none", "nan"):
        return "Không ghi tên hàng"
    if chieu == "BAN" and "thue gtgt" in t:
        return "Diễn giải ghi là thuế GTGT đầu ra"
    return next((n for n, p in (NHOM_MUA if chieu == "MUA" else NHOM_BAN) if re.search(p, t)), KHAC)


def so(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def bang(tep, sheet):
    wb = openpyxl.load_workbook(tep, read_only=True, data_only=True)
    it = wb[sheet].iter_rows(values_only=True)
    for r in it:  # dòng tiêu đề cột
        if r and ("Nam" in r):
            h = r
            break
    ra = [dict(zip(h, r)) for r in it if r and any(v is not None for v in r)]
    wb.close()
    return ra


def ngay(v):
    return v.date() if hasattr(v, "date") else v


def gom(kq12, nkc):
    """Dòng: (chiều, năm, nhóm, tên, giá trị, nguồn, ngày, đối tác, MST, số HĐ)."""
    ds, bk = [], collections.defaultdict(list)
    for x in bang(kq12, "IN02_BangKe"):
        if str(x["Tinh_vao_tong"]) != "Có" or not str(x["Nam"]).isdigit() or not 2000 <= int(x["Nam"]) <= 2100:
            continue
        y, gt, d, chieu = int(x["Nam"]), so(x["GT_chua_thue"]), ngay(x["Ngay_HD"]), str(x["Chieu"]).upper()
        if y in nkc:
            if chieu == "MUA":
                bk[(d, round(gt))].append(x)
            continue
        ten = str(x["Mat_hang"] or "").strip()
        ds.append((chieu, y, nhom(ten, chieu), ten, gt, "Bảng kê", d, str(x["Ten_DoiTac"] or ""), str(x["MST_chuan"] or ""), x["So_HD"]))
    if nkc:
        import nguon
    for y, tep in sorted(nkc.items()):
        for l in nguon.doc_nkc(Path(tep)):
            d, ten = ngay(l["gs"]), str(l["dg"] or "").strip()
            if l["no"] and l["du"].startswith(("111", "112", "331")) and l["tk"][:1] in "126" and not l["tk"].startswith(("111", "112", "133", "131")):
                kho = bk.get((d, round(l["no"])))
                x = kho.pop(0) if kho else {}
                ds.append(("MUA", y, nhom(ten, "MUA"), ten, l["no"], "Nhật ký chung", d, str(x.get("Ten_DoiTac") or ""), str(x.get("MST_chuan") or ""), x.get("So_HD", "")))
            if l["tk"].startswith("511") and not l["du"].startswith("911"):
                if l["co"]:
                    ds.append(("BAN", y, nhom(ten, "BAN"), ten, l["co"], "Nhật ký chung", d, "", "", ""))
                if l["no"]:
                    ds.append(("BAN", y, "Ghi giảm doanh thu", ten, -l["no"], "Nhật ký chung", d, "", "", ""))
    return ds


def bctc(kq11):
    ra = {}
    for x in bang(kq11, "IN04_BCTC_TNDN"):
        k = {("KQKD", "1"): "dt", ("KQKD", "11"): "gv", ("CDKT", "140"): "htk"}.get((x["Bao_cao"], str(x["Ma_so"]).replace("ct", "").lstrip("0")))
        if k and x["So_nam_nay"] not in (None, "None"):
            ra[(k, int(x["Nam"]))] = so(x["So_nam_nay"])
    return ra


def nhan_xet(ds, bc, nkc):
    """Chỉ nêu điểm có số vượt ngưỡng; là điểm cần xác minh."""
    t = collections.defaultdict(float)
    for r in ds:
        t[(r[2] if r[0] == "MUA" else "ban:" + r[2], r[1])] += r[4]
        t[(r[0], r[1])] += r[4]
    nam = sorted({r[1] for r in ds})
    xd = {y: t[("Xăng", y)] + t[("Dầu diesel", y)] for y in nam}
    ra = []
    vuot = [y for y in nam if bc.get(("gv", y)) and xd[y] > bc[("gv", y)]]
    if vuot:
        ra.append(("Xăng dầu mua vào lớn hơn giá vốn hàng bán trên BCTC.", "; ".join(f"{y}: {xd[y] / bc[('gv', y)]:.0%} giá vốn" for y in vuot),
                   "Sổ chi phí 154, 632; định mức nhiên liệu theo xe; lệnh điều xe, nhật trình; bảng tính đơn giá xe."))
    cc = [y for y in nam if xd[y]]
    if cc:
        ra.append(("Cơ cấu nhiên liệu: đối chiếu với loại nhiên liệu của từng xe.", "; ".join(f"{y}: xăng {t[('Xăng', y)] / xd[y]:.0%}" for y in cc),
                   "Danh sách xe đang dùng (sở hữu, thuê), loại nhiên liệu; hợp đồng thuê xe ghi bên chịu nhiên liệu."))
    for ten in ("Dầu nhớt, ắc quy", "Sửa chữa, phụ tùng", "Thuê xe, thuê vận chuyển"):
        v = sorted(t[(ten, y)] for y in nam if t[(ten, y)])
        giua = v[len(v) // 2] if v else 0
        dot = [y for y in nam if giua and t[(ten, y)] > 5 * giua and t[(ten, y)] >= 200e6]
        if dot:
            ra.append((f"{ten} tăng đột biến (trên 5 lần mức giữa các năm).", "; ".join(f"{y}: {t[(ten, y)] / 1e6:,.0f} triệu".replace(",", ".") for y in dot),
                       "Phiếu nhập, xuất kho; xe được thay, sửa; hợp đồng, giao nhận; quan hệ với người bán."))
    au = sum(r[4] for r in ds if r[0] == "BAN" and r[2] == "Ăn uống, tiếp khách")
    if au:
        ra.append(("Có doanh thu ăn uống, tiếp khách, khác ngành vận tải.", f"{au / 1e6:,.0f} triệu".replace(",", "."), "Hóa đơn, hợp đồng, chi phí đầu vào, ngành nghề đăng ký."))
    ra.append(("Giới hạn của phân tích.", "Không có số lượng, đơn giá. " + (f"Năm {', '.join(map(str, sorted(nkc)))} theo nhật ký chung, năm khác theo bảng kê." if nkc else "Số theo bảng kê."),
               "Đề nghị hóa đơn có số lít, đơn giá để đối chiếu giá và định mức."))
    return ra


def xuat(ds, bc, nkc, ra, tieu_de):
    nam = list(range(min(r[1] for r in ds), max(r[1] for r in ds) + 1))
    k = len(nam)
    cong = k + 2
    out = openpyxl.Workbook()
    S = out.active
    S.title = "Tong_hop"
    canh = Side(style="thin")
    vien = Border(left=canh, right=canh, top=canh, bottom=canh)
    NX = out.create_sheet("Nhan_xet")
    CT = out.create_sheet("Chi_tiet")
    CT.append(["CHI TIẾT MẶT HÀNG MUA VÀO, BÁN RA"])
    CT.append(["Chiều", "Năm", "Nhóm", "Tên hàng, diễn giải", "Giá trị chưa thuế", "Nguồn", "Ngày", "Đối tác (nếu ghép được)", "MST", "Số hóa đơn"])
    for r in ds:
        CT.append(["(nguồn ghi lỗi)" if str(v).startswith(("#N/A", "#REF", "#VAL", "#NAME", "#DIV")) else v for v in r])
        for c in CT[CT.max_row]:
            if c.data_type == "f":  # tên hàng bắt đầu bằng = giữ dạng chữ
                c.data_type = "s"
    cuoi = CT.max_row
    vung = lambda c: f"Chi_tiet!${c}$3:${c}${cuoi}"
    S.append([f"ĐÁNH GIÁ MẶT HÀNG MUA VÀO, BÁN RA - {tieu_de}"])
    S.append(["Giá trị chưa thuế, đồng."])
    kieu = {}

    def khoi(ten, chieu):
        g = collections.defaultdict(float)
        for r in ds:
            if r[0] == chieu:
                g[r[2]] += r[4]
        S.append([])
        S.append([ten] + nam + ["Cộng"])
        h = S.max_row
        kieu[h] = "dau"
        for x, _ in sorted(g.items(), key=lambda a: -a[1]):
            r = S.max_row + 1
            S.append([x] + [f'=SUMIFS({vung("E")},{vung("A")},"{chieu}",{vung("C")},$A{r},{vung("B")},{y})' for y in nam] + [f"=SUM(B{r}:{L(k + 1)}{r})"])
        e = S.max_row
        S.append(["Tổng"] + [f"=SUM({L(j)}{h + 1}:{L(j)}{e})" for j in range(2, cong + 1)])
        kieu[S.max_row] = "tong"
        return h, S.max_row

    hm, tm = khoi("MUA VÀO theo nhóm", "MUA")
    hb, tb = khoi("BÁN RA theo nhóm", "BAN")
    S.append([])
    S.append(["Chỉ số"] + nam + ["Cộng"])
    kieu[S.max_row] = "dau"

    def dong(ten, f, dang="0.00%"):
        S.append([ten] + [f(L(j)) for j in range(2, cong + 1)])
        kieu[S.max_row] = dang

    nl = [next((r for r in range(hm + 1, tm) if S.cell(r, 1).value == x), None) for x in ("Xăng", "Dầu diesel")]
    xang = lambda c: f"N({c}{nl[0]})" if nl[0] else "0"
    dau_do = lambda c: f"N({c}{nl[1]})" if nl[1] else "0"
    dong("Xăng + dầu diesel (đồng)", lambda c: f"={xang(c)}+{dau_do(c)}", "#,##0")
    nr = S.max_row
    dong("Xăng + dầu / doanh thu bán ra", lambda c: f'=IF({c}{tb}=0,"",{c}{nr}/{c}{tb})')
    dong("Tỷ trọng xăng trong xăng dầu", lambda c: f'=IF({c}{nr}=0,"",{xang(c)}/{c}{nr})')
    dong("Mua vào / bán ra", lambda c: f'=IF({c}{tb}=0,"",{c}{tm}/{c}{tb})')
    S.append([])
    S.append(["Đối chiếu với báo cáo tài chính"] + nam)
    kieu[S.max_row] = "dau"
    for ten, key in (("Doanh thu thuần theo BCTC", "dt"), ("Giá vốn hàng bán theo BCTC", "gv"), ("Hàng tồn kho cuối năm", "htk")):
        S.append([ten] + [bc.get((key, y)) for y in nam])
        kieu[S.max_row] = "#,##0"
        if key == "gv":
            gv = S.max_row
    S.append(["Xăng + dầu / giá vốn"] + [f'=IF(N({L(j)}{gv})=0,"",{L(j)}{nr}/{L(j)}{gv})' for j in range(2, k + 2)])
    kieu[S.max_row] = "0.00%"

    NX.append(["NHẬN XÉT VÀ NỘI DUNG ĐỀ NGHỊ GIẢI TRÌNH (điểm cần xác minh, chưa phải kết luận)"])
    NX.append(["STT", "Nội dung", "Số liệu", "Cần kiểm tra"])
    for i, r in enumerate(nhan_xet(ds, bc, nkc), 1):
        NX.append([i, *r])

    for ws, rong, dau in ((S, [40] + [15] * k + [17], 0), (NX, [6, 55, 60, 55], 2), (CT, [8, 7, 34, 60, 18, 16, 12, 44, 18, 12], 2)):
        for row in ws.iter_rows():
            for c in row:
                dam = c.row == 1 or c.row == dau or (ws is S and kieu.get(c.row) in ("dau", "tong"))
                c.font = Font(name=F, size=12, bold=dam)
                if ws is not CT or c.row <= 2:
                    c.alignment = Alignment(vertical="top", wrap_text=c.row > (3 if ws is S else 1))
        for i, w in enumerate(rong):
            ws.column_dimensions[L(i + 1)].width = w
        ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    for row in S.iter_rows(min_row=3):
        r = row[0].row
        if not any(c.value is not None for c in row):
            continue
        for c in row:
            c.border = vien
            if kieu.get(r) == "dau":
                c.fill = PatternFill("solid", fgColor="D9E1F2")
            elif c.column > 1:
                c.number_format = "0.00%" if kieu.get(r) == "0.00%" else "#,##0"
    for row in NX.iter_rows(min_row=2):
        for c in row:
            c.border = vien
    for r in range(3, cuoi + 1):
        CT.cell(r, 5).number_format, CT.cell(r, 7).number_format = "#,##0", "dd/mm/yyyy"
    for c in CT[2]:
        c.fill = PatternFill("solid", fgColor="D9E1F2")
    S.freeze_panes, CT.freeze_panes, CT.auto_filter.ref = "B3", "A3", f"A2:J{cuoi}"
    out.save(ra)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--kq11", required=True)
    ap.add_argument("--kq12", required=True)
    ap.add_argument("--nkc", action="append", default=[], help="năm=tệp")
    ap.add_argument("--ra", required=True)
    ap.add_argument("--tieu-de", default="")
    a = ap.parse_args(argv)
    if Path(a.ra).exists():
        raise SystemExit("Tệp ra đã có, không ghi đè")
    nkc = {int(y): p for y, p in (x.split("=", 1) for x in a.nkc)}
    ds, bc = gom(a.kq12, nkc), bctc(a.kq11)
    xuat(ds, bc, nkc, a.ra, a.tieu_de)
    t = collections.defaultdict(float)
    for r in ds:
        t[(r[0], r[1])] += r[4]
    for y in sorted({r[1] for r in ds}):
        print(y, "mua", round(t[("MUA", y)]), "bán", round(t[("BAN", y)]))
    for r in nhan_xet(ds, bc, nkc):
        print("-", r[0], r[1])


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
