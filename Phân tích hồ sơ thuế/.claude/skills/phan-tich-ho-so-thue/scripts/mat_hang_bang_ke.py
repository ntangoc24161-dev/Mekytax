"""Đánh giá mặt hàng mua vào, bán ra từ cột "Mặt hàng" của bảng kê công ty đã chuẩn hóa.

    python mat_hang_bang_ke.py <Bang_ke_cty_chuan_hoa.xlsx> <tệp ra.xlsx>

Dùng khi không có sổ kho TK 156 (có sổ kho thì dùng danh_gia_mat_hang_nxt.py). Không có số lượng, đơn giá nên không tính định mức.
Nhóm theo từ khóa trong tên hàng; bộ từ khóa theo ngành xi mạ, công ty ngành khác phải rà lại sheet Ten_hang.
"""
import collections
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

NHOM = (  # thứ tự quyết định: khớp trước thắng
    ("Điện, nước", r"^(TIỀN )?ĐIỆN( |$)(?!TRỞ|THOẠI|TỬ)|^NƯỚC$"),
    ("Thuê kho, xưởng", r"THUÊ"),
    ("Xử lý nước thải, rác", r"NƯỚC THẢI|^RÁC|CHẤT THẢI"),
    ("Ăn uống, tiếp khách", r"CƠM|TIẾP KHÁCH|^BIA|NƯỚC UỐNG|NƯỚC KHO|ĂN UỐNG|SUẤT ĂN"),
    ("Nhiên liệu", r"XĂNG|XĂMG|DẦU DO"),
    ("Sơn", r"^SƠN"),
    ("Kẽm, kim loại mạ", r"^(MUA )?KẼM|KIM LOẠI ĐỒNG"),
    ("Hóa chất, phụ liệu xi mạ", r"CHẤT|COLDIP|COLSID|A ?X[IÍ]T|ACID|HCL|NAOH|NH4CL|KEO|7 MÀU|BẢY MÀU|ĐEN A|MÀI|BÓNG|DẦU (CẮT|DẬP|CHỐNG)|HNO3|H3PO4|PHỤ GIA|THAN HOẠT|BỘT"),
    ("Bao bì, bảo hộ", r"BAO|LƯỚI|BẠT"),
    ("Sắt thép, phụ tùng, tài sản, sửa chữa", r"SẮT|THÉP|TÔN|CÁP|DÂY|NHỰA|LỒNG|MÁY|MÀN HÌNH|SỬA|BƠM|MÓC|HỘP|HÔP|PCCC|NHÔNG|BAS"),
)


def nhom(ten):
    return next((n for n, p in NHOM if re.search(p, ten)), "Khác, chưa xếp nhóm")


def doc(vao):
    wb = openpyxl.load_workbook(vao, read_only=True, data_only=True)
    dl = {}
    for chieu, s in (("mua", "Bang_ke_mua_vao"), ("ban", "Bang_ke_ban_ra")):
        it = wb[s].iter_rows(values_only=True)
        h = {x: i for i, x in enumerate(next(it))}
        dl[chieu] = [dict(y=r[h["Ngay_HD"]].year, ngay=r[h["Ngay_HD"]], so=r[h["So_HD"]], ten=" ".join(str(r[h["Mat_hang"]] or "").upper().split()).strip("' "),
                          gt=r[h["GT_chua_thue"]] or 0, dt=" ".join(str(r[h["Ten_doitac"]] or "").split()), mst=str(r[h["MST_goc"]] or ""))
                     for r in it if r[h["Ngay_HD"]]]
    wb.close()
    return dl


def cau_hoi(d, an_ca=None):
    """Câu hỏi gửi công ty về mặt hàng (viết trung tính). an_ca: {năm: tiền ăn giữa ca trên bảng lương}. Cùng khuôn với cau_con_sot."""
    p = d.h.tep("bang_ke")
    try:
        dl = doc(p) if p else None
    except KeyError:  # bảng kê chưa chuẩn hóa, không có cột Mat_hang
        dl = None
    if not dl or not any(x["ten"] for x in dl["mua"]):
        return []
    mua, ban = [x for x in dl["mua"] if x["y"] in d.ky], [x for x in dl["ban"] if x["y"] in d.ky]
    nam = sorted({x["y"] for x in mua})
    dt_ = {y: sum(x["gt"] for x in ban if x["y"] == y) for y in nam}
    ra = []

    def them(ten_sheet, noi_dung, so_tien, cach_hieu, chung_tu, cot, dong, rong):
        if dong:
            ra.append(dict(ten_sheet=ten_sheet, nhom="Giá vốn, chi phí", noi_dung=noi_dung, so_tien=so_tien, cach_hieu=cach_hieu, chung_tu=chung_tu,
                           cot=cot + ["Giải trình của công ty", "Chứng từ kèm theo"], dong=[r + [None, None] for r in dong], rong=(10,) + rong + (40, 26)))

    def hoa_don(ds):
        return [[x["ngay"].strftime("%d/%m/%Y"), str(x["so"]), x["mst"], x["dt"], x["ten"], round(x["gt"])] for x in sorted(ds, key=lambda x: x["ngay"])]

    cot_hd, rong_hd = ["Ngày hóa đơn", "Số hóa đơn", "MST người bán", "Người bán", "Mặt hàng", "Giá trị chưa thuế"], (12, 11, 15, 40, 28, 16)
    son = [x for x in mua if nhom(x["ten"]) == "Sơn"]
    if son and not any(re.search(r"\bSƠN\b", x["ten"]) for x in ban):
        them("M1_Mat_hang_son", "Giải trình hàng mua là sơn trong khi hóa đơn bán ra không ghi dịch vụ sơn: mục đích, nơi sử dụng, đơn hàng được phục vụ; "
             "cung cấp phiếu nhập, phiếu xuất kho.", round(sum(x["gt"] for x in son)), "Giá trị mua sơn chưa thuế",
             "Hợp đồng, đơn đặt hàng, phiếu nhập, xuất kho, hợp đồng bán tương ứng", cot_hd, hoa_don(son), rong_hd)
    vt = {y: sum(x["gt"] for x in mua if x["y"] == y and nhom(x["ten"]) in ("Hóa chất, phụ liệu xi mạ", "Kẽm, kim loại mạ")) for y in nam}
    tl = {y: vt[y] / dt_[y] for y in nam if dt_[y] and vt[y]}
    if len(tl) >= 3:
        giua = sorted(tl.values())[len(tl) // 2]
        cao = [y for y in tl if tl[y] >= 1.3 * giua]
        if cao:
            them("M2_Vat_tu_doanh_thu", f"Giải trình giá trị mua hóa chất, kẽm so với doanh thu năm {', '.join(map(str, cao))} cao hơn các năm khác: "
                 "định mức tiêu hao, tồn kho đầu và cuối năm theo số lượng, giá trị.", round(sum(vt[y] for y in cao)), "Giá trị mua của các năm nêu",
                 "Định mức tiêu hao, sổ nhập xuất tồn, biên bản kiểm kê", ["Năm", "Mua hóa chất, kẽm", "Doanh thu trên bảng kê bán ra", "Tỷ lệ mua trên doanh thu"],
                 [[str(y), round(vt[y]), round(dt_[y]), f"{tl[y]:.1%}"] for y in sorted(tl)], (8, 20, 24, 18))
    com = {y: sum(x["gt"] for x in mua if x["y"] == y and re.search(r"CƠM|SUẤT ĂN", x["ten"])) for y in nam}
    if any(com.values()) and an_ca and any(an_ca.values()):
        them("M3_Tien_an", "Giải trình việc vừa mua cơm, suất ăn vừa chi tiền ăn giữa ca trên bảng lương: đối tượng được ăn, số suất, đơn giá, quy chế.",
             round(sum(com.values())), "Giá trị mua cơm, suất ăn chưa thuế", "Quy chế, bảng chấm cơm, hợp đồng cung cấp suất ăn, bảng lương",
             ["Năm", "Mua cơm, suất ăn", "Ăn giữa ca trên bảng lương"],
             [[str(y), round(com[y]), round(an_ca[y]) if y in an_ca else "Chưa có bảng lương"] for y in nam if com[y] or an_ca.get(y)], (8, 22, 26))
    dn = {y: (sum(x["gt"] for x in mua if x["y"] == y and re.search(r"^(TIỀN )?ĐIỆN( |$)(?!TRỞ|THOẠI|TỬ)", x["ten"])),
              sum(x["gt"] for x in mua if x["y"] == y and nhom(x["ten"]) == "Thuê kho, xưởng")) for y in nam}
    thieu = [y for y in nam if not any(dn[y])]
    if thieu and len(thieu) < len(nam):
        them("M4_Dien_thue_xuong", f"Bảng kê mua vào năm {', '.join(map(str, thieu))} không có tiền điện, tiền thuê kho xưởng: giải trình địa điểm sản xuất, "
             "bên trả tiền điện, tiền thuê, chứng từ và cách hạch toán.", None, "So giữa các năm, không phải số tiền chênh",
             "Hợp đồng thuê, chứng từ trả tiền điện, tiền thuê, sổ chi phí", ["Năm", "Tiền điện trên bảng kê", "Tiền thuê trên bảng kê"],
             [[str(y), round(dn[y][0]), round(dn[y][1])] for y in nam], (8, 22, 22))
    bao = [x for x in mua if re.search(r"BAO TẢI|BAO CÁM|LƯỚI MÈO", x["ten"])]
    them("M5_Bao_bi", "Giải trình mục đích mua bao tải, bao cám, lưới: dùng cho công đoạn, đơn hàng nào; người nhận, nơi giao.",
         round(sum(x["gt"] for x in bao)), "Giá trị mua chưa thuế", "Phiếu nhập, xuất kho, biên bản giao nhận", cot_hd, hoa_don(bao), rong_hd)
    return ra


def main(vao, ra):
    wb = openpyxl.load_workbook(vao, read_only=True, data_only=True)
    dl = {}
    for chieu, s in (("mua", "Bang_ke_mua_vao"), ("ban", "Bang_ke_ban_ra")):
        it = wb[s].iter_rows(values_only=True)
        h = {x: i for i, x in enumerate(next(it))}
        dl[chieu] = [dict(y=r[h["Ngay_HD"]].year, ten=" ".join(str(r[h["Mat_hang"]] or "").upper().split()).strip("' "), gt=r[h["GT_chua_thue"]] or 0,
                          dt=" ".join(str(r[h["Ten_doitac"]] or "").split()), mst=str(r[h["MST_goc"]] or "")) for r in it if r[h["Ngay_HD"]]]
    nam = sorted({x["y"] for v in dl.values() for x in v})
    tong = {c: {y: sum(x["gt"] for x in dl[c] if x["y"] == y) for y in nam} for c in dl}
    out = openpyxl.Workbook()
    out.remove(out.active)

    def sheet(ten, ghi, cot, dong, rong, pt=()):
        ws = out.create_sheet(ten)
        for r in ([ghi], [], cot, *dong):
            ws.append(list(r))
        for row in ws.iter_rows(min_row=3):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if c.row == 3:
                    c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")
                elif isinstance(c.value, float):
                    c.number_format = "0.0%" if c.column - 1 in pt else "#,##0"
                elif isinstance(c.value, int) and c.column > 1:
                    c.number_format = "#,##0"
        for i, w in enumerate(rong):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
        ws.freeze_panes = "B4"

    ds_nhom = [n for n, _ in NHOM] + ["Khác, chưa xếp nhóm"]
    gia = {(n, y): 0 for n in ds_nhom for y in nam}
    for x in dl["mua"]:
        gia[(nhom(x["ten"]), x["y"])] += x["gt"]
    ds_nhom.sort(key=lambda n: -sum(gia[(n, y)] for y in nam))
    cot = ["Nhóm"] + [str(y) for y in nam] + ["Cộng"]
    sheet("Nhom_mua_vao", "Giá trị mua chưa thuế theo nhóm mặt hàng (bảng kê công ty).", cot,
          [[n] + [round(gia[(n, y)]) for y in nam] + [round(sum(gia[(n, y)] for y in nam))] for n in ds_nhom]
          + [["Tổng mua"] + [round(tong["mua"][y]) for y in nam] + [round(sum(tong["mua"].values()))],
             ["Tổng bán ra"] + [round(tong["ban"][y]) for y in nam] + [round(sum(tong["ban"].values()))]],
          (38,) + (15,) * (len(nam) + 1))
    tl = lambda a, b: a / b if b else None
    sheet("Ty_le_tren_doanh_thu", "Giá trị mua từng nhóm trên doanh thu bán ra cùng năm. Mua không bằng tiêu hao (có tồn kho); biến động lớn là điểm cần hỏi.", cot[:-1],
          [[n] + [tl(float(gia[(n, y)]), tong["ban"][y]) for y in nam] for n in ds_nhom]
          + [["Tổng mua / bán ra"] + [tl(float(tong["mua"][y]), tong["ban"][y]) for y in nam]], (38,) + (10,) * len(nam), tuple(range(1, len(nam) + 1)))
    ncc = []
    for n in ds_nhom:
        c, t = collections.Counter(), collections.defaultdict(set)
        for x in dl["mua"]:
            if nhom(x["ten"]) == n:
                c[(x["mst"], x["dt"].upper())] += x["gt"]
                t[(x["mst"], x["dt"].upper())].add(x["y"])
        s = sum(c.values())
        ncc += [[n, m, ten, f"{min(t[(m, ten)])}-{max(t[(m, ten)])}", round(v), tl(float(v), s)] for (m, ten), v in c.most_common(5)]
    sheet("Nguoi_ban_theo_nhom", "Năm người bán lớn nhất mỗi nhóm.", ["Nhóm", "MST", "Người bán", "Năm", "Giá trị", "Tỷ trọng trong nhóm"], ncc,
          (34, 16, 60, 11, 16, 12), (5,))
    c, k = collections.Counter(), collections.Counter()
    for x in dl["ban"]:
        n = "Gia công xi mạ, xử lý bề mặt" if re.search(r"GIA CÔNG|XI MẠ|XỬ LÝ BỀ MẶT", x["ten"]) else "Bán ra khác"
        c[(n, x["y"])] += x["gt"]
        k[n] += x["gt"]
    sheet("Ban_ra", "Doanh thu theo loại trên bảng kê bán ra.", ["Loại"] + [str(y) for y in nam] + ["Cộng"],
          [[n] + [round(c[(n, y)]) for y in nam] + [round(k[n])] for n in k], (38,) + (15,) * (len(nam) + 1))
    kh = collections.Counter()
    for x in dl["ban"]:
        kh[(x["mst"], x["dt"].upper())] += x["gt"]
    sheet("Khach_hang", "Hai mươi khách hàng lớn nhất.", ["MST", "Khách hàng", "Giá trị", "Tỷ trọng"],
          [[m, ten, round(v), tl(float(v), sum(kh.values()))] for (m, ten), v in kh.most_common(20)], (16, 66, 18, 10), (3,))
    ten = collections.defaultdict(lambda: [0, 0.0])
    for ch in dl:
        for x in dl[ch]:
            g = ten[(ch, x["ten"])]
            g[0] += 1
            g[1] += x["gt"]
    sheet("Ten_hang", "Tên hàng nguyên văn và nhóm đã xếp, để rà lại.", ["Chiều", "Tên hàng", "Nhóm", "Số dòng", "Giá trị"],
          [[ch, t, nhom(t) if ch == "mua" else "", v[0], round(v[1])] for (ch, t), v in sorted(ten.items(), key=lambda z: (z[0][0], -z[1][1]))],
          (8, 70, 34, 9, 18))
    out.save(ra)
    for n in ds_nhom:
        print(n, round(sum(gia[(n, y)] for y in nam) / 1e6), "|", " ".join(f"{gia[(n, y)] / tong['ban'][y] * 100:.1f}" if tong["ban"][y] else "-" for y in nam))
    print("năm", nam, "| bán", [round(tong["ban"][y] / 1e6) for y in nam], "| mua", [round(tong["mua"][y] / 1e6) for y in nam])
    print("bán ra:", {n: round(v / 1e6) for n, v in k.items()})
    print("khách lớn:", [(t[:30], round(v / sum(kh.values()) * 100, 1)) for (m, t), v in kh.most_common(5)])
    for x in ncc:
        if x[0] in ("Sơn", "Ăn uống, tiếp khách", "Hóa chất, phụ liệu xi mạ", "Kẽm, kim loại mạ", "Khác, chưa xếp nhóm") and x[5] > 0.12:
            print(" ", x[0], "|", x[2][:50], x[3], round(x[4] / 1e6), f"{x[5]:.0%}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(*sys.argv[1:3])
