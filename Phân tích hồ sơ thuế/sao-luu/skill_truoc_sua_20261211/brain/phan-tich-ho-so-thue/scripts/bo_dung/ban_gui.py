"""Bản gửi công ty: hướng dẫn, danh mục câu hỏi, sheet gộp theo nội dung. Câu nào không có dữ liệu thì không sinh. Không đưa thông tin nội bộ."""
import collections
import math

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

import nguon as N

F = "Times New Roman"
VIEN = Side(style="thin", color="A6A6A6")
KHUNG = Border(left=VIEN, right=VIEN, top=VIEN, bottom=VIEN)
NHOM = dict(A=("A_Thue_GTGT_Hoa_don", "THUẾ GIÁ TRỊ GIA TĂNG VÀ HÓA ĐƠN"), B=("B_Doanh_thu_Cong_no", "DOANH THU, HỢP ĐỒNG, CÔNG NỢ"),
            C=("C_Gia_von_Chi_phi", "GIÁ VỐN, CHI PHÍ VÀ TỒN KHO"), D=("D_Thanh_toan_Nguoi_ban", "THANH TOÁN VÀ NGƯỜI BÁN"),
            E=("E_Lao_dong_TNCN", "LAO ĐỘNG, TIỀN LƯƠNG VÀ THUẾ THU NHẬP CÁ NHÂN"), F=("F_Lai_vay_Tai_san", "LÃI VAY, TÀI SẢN VÀ NỘI DUNG KHÁC"))
CHUA, GOM, KHAC = "Chưa gồm thuế GTGT", "Gồm thuế GTGT", "Theo chứng từ"


def cau_hoi(h, d):
    """[dict(nhom, noi_dung, so_tien, cach_hieu, chung_tu, bang=[(cot, dong, tong, ghi_chu)])] - chỉ câu có dữ liệu."""
    ky, kq2, nkc = h.ky, d["kq2"], d["nkc"]
    ten = d["ten_theo_mst"]
    hoa_don = d["bang_ke"] or d["hddt"]
    ra = []

    def them(nhom, noi_dung, so_tien, cach_hieu, chung_tu, *bang):
        bang = [b for b in bang if b and b[1]]
        if bang:
            ra.append(dict(nhom=nhom, noi_dung=noi_dung, so_tien=so_tien, cach_hieu=cach_hieu, chung_tu=chung_tu, bang=bang))

    # A
    if d["to_khai"]:
        theo_quy = collections.defaultdict(float)
        for x in d["hddt"]:
            theo_quy[(x["ngay"].year, (x["ngay"].month - 1) // 3 + 1)] += x["gt"]
        dong = []
        for k, v in sorted(d["to_khai"].items()):
            v23 = N.tv.so_tien(v.get("ct23"))
            if k[0] in ky and abs(theo_quy.get(k, 0) - v23) > 1000:
                dong.append((f"Q{k[1]}/{k[0]}", v23, round(theo_quy.get(k, 0)), round(theo_quy.get(k, 0) - v23)))
        them("A", "Giải trình chênh lệch giữa hóa đơn điện tử mua vào và chỉ tiêu [23] trên tờ khai thuế GTGT theo quý",
             sum(abs(r[3]) for r in dong), CHUA, "Bảng kê hóa đơn chưa kê khai, sổ chi tiết liên quan",
             (("Quý", "Tờ khai [23]", "Hóa đơn điện tử", "Chênh lệch"), dong, (), None))
    them("A", "Giải trình các dòng có trên bảng kê mua vào nhưng không thấy trên hóa đơn điện tử", sum(x["gt"] for x in d["chi_bang_ke"]), CHUA,
         "Hóa đơn gốc, chứng từ thanh toán",
         (("Số hóa đơn", "Ngày", "MST người bán", "Tên người bán", "Giá trị", "Thuế GTGT"),
          [(x["so"], x["ngay"], x["mst"], ten.get(x["mst"], ""), x["gt"], x.get("thue", 0)) for x in d["chi_bang_ke"]], (4, 5), None))
    # B
    nam_cuoi = [r for r in kq2["phai_thu"] if r["Năm"] == ky[-1] and N.loc_so(r.get("Dư Có cuối năm")) > 0]
    them("B", "Giải trình số dư người mua trả tiền trước: tiến độ, khối lượng đã hoàn thành chưa xuất hóa đơn, thời điểm ghi nhận doanh thu",
         sum(r["Dư Có cuối năm"] for r in nam_cuoi), "Số tiền khách hàng trả trước", "Hợp đồng, nghiệm thu, bàn giao, đối chiếu công nợ",
         (("Mã đối tượng", "Khách hàng", f"Dư Có cuối {ky[-1]}"), [(r["Mã đối tượng"], r["Tên đối tượng"], r["Dư Có cuối năm"]) for r in nam_cuoi], (2,), None))
    tra = [(l["ct"], l["gs"], l["no"] or l["co"], l["dg"], loai) for l in nkc for loai, ok in
           (("Trả lại khách hàng bằng tiền mặt", l["tk"].startswith("131") and l["du"].startswith("111") and l["no"]),
            ("Người bán trả lại tiền", l["tk"].startswith("331") and l["du"][:3] in ("111", "112") and l["co"])) if ok]
    them("B", "Giải trình các khoản chi tiền mặt trả lại khách hàng và các khoản người bán trả lại tiền", None, KHAC,
         "Biên bản thanh lý, hoàn cọc, xác nhận người nhận hoặc trả, chứng từ tiền ban đầu",
         (("Chứng từ", "Ngày", "Số tiền", "Nội dung trên sổ", "Loại"), sorted(tra, key=lambda x: (x[4], x[1])), (), None))
    no = [r for r in kq2["phai_tra"] if r["Năm"] == ky[-1] and N.loc_so(r.get("Dư Có cuối năm")) > 0]
    them("B", "Cung cấp chi tiết số dư phải trả người bán cuối kỳ và tuổi nợ", sum(r["Dư Có cuối năm"] for r in no), "Số dư công nợ",
         "Hợp đồng, đối chiếu công nợ, chứng từ thanh toán sau kỳ",
         (("Mã đối tượng", "Người bán", f"Dư Có cuối {ky[-1]}"), [(r["Mã đối tượng"], r["Tên đối tượng"], r["Dư Có cuối năm"]) for r in sorted(no, key=lambda r: -r["Dư Có cuối năm"])], (2,), None))
    hd = [r for r in kq2["hop_dong"] if r.get("Trạng thái ghép") != "KHỚP_HĐ" or N.loc_so(r.get("Doanh thu TK 511")) <= N.loc_so(r.get("Giá vốn theo hợp đồng"))]
    them("B", "Giải trình hợp đồng có giá vốn lớn hơn doanh thu, hoặc doanh thu, giá vốn chưa ghép được; xác nhận mã hợp đồng", None, CHUA,
         "Hợp đồng, phụ lục, nghiệm thu, bảng tập hợp chi phí",
         (("Năm", "Mã hợp đồng", "Khách hàng", "Doanh thu", "Giá vốn"),
          [(r["Năm"], r.get("Mã hợp đồng"), r.get("Khách hàng"), r.get("Doanh thu TK 511"), r.get("Giá vốn theo hợp đồng")) for r in hd], (), None))
    # C
    dd = d["do_dang"]
    them("C", "Giải trình chi phí dở dang cuối kỳ theo từng hợp đồng và thời điểm nghiệm thu", sum(x[2] for x in dd), CHUA,
         "Kiểm kê, chi phí dở dang theo hợp đồng, nghiệm thu, hóa đơn xuất sau kỳ",
         (("Mã hợp đồng", "Khách hàng", "Chi phí chưa nghiệm thu"), sorted(dd, key=lambda x: -x[2]), (2,), "Theo bảng tổng hợp chi phí của công ty."))
    cs = lambda y, t, i: (d["so_cai"][y].get(t, {}).get("cs") or (0, 0))[i]
    gap = [(y, cs(y, "621", 0), cs(y, "152", 1), cs(y, "621", 0) - cs(y, "152", 1)) for y in ky if cs(y, "621", 0) > cs(y, "152", 1)]
    them("C", "Đối chiếu chi phí nguyên vật liệu trực tiếp (TK 621) với giá trị xuất kho (TK 152)", sum(x[3] for x in gap), CHUA,
         "Bảng đối chiếu theo nguồn: xuất kho, mua đưa thẳng, khác; phiếu xuất kho",
         (("Năm", "Phát sinh Nợ 621", "Xuất kho 152", "Chênh lệch"), gap, (), "Chênh lệch gồm cả khoản mua đưa thẳng, không qua kho."))
    kho = [(r["Năm"], r.get("Ngày ghi"), r["Chứng từ"], r.get("Số HĐ"), r.get("Người bán"), r.get("Giá trị"), r.get("Mặt hàng")) for r in kq2["khong_qua_kho"]]
    them("C", "Giải trình vật tư mua ghi thẳng chi phí, giá vốn, xây dựng cơ bản, không qua nhập kho", sum(N.loc_so(x[5]) for x in kho), CHUA,
         "Biên bản giao nhận, vận chuyển, công trình sử dụng, người nhận",
         (("Năm", "Ngày ghi", "Chứng từ", "Số hóa đơn", "Người bán", "Giá trị", "Mặt hàng"), kho, (5,), None))
    thang = [(l["y"], l["gs"], l["ct"], l["tk"], l["no"], l["dg"]) for l in nkc if l["no"] and
             ((l["tk"].startswith("154") and (l["du"][:3] in ("331", "111", "112") if h.cfg.get("che_do") == "TT133" else l["du"][:3] not in ("621", "622", "627")))
              or (l["tk"].startswith("632") and l["du"][:3] not in ("154", "155", "156", "157")))]
    them("C", "Giải trình các khoản ghi thẳng vào chi phí dở dang (154) hoặc giá vốn (632)", sum(x[4] for x in thang), CHUA,
         "Hóa đơn, hợp đồng, nghiệm thu, hợp đồng bán tương ứng",
         (("Năm", "Ngày", "Chứng từ", "TK ghi Nợ", "Số tiền", "Nội dung"), thang, (4,), None))
    # D
    # chi lương qua TK 334, bảo hiểm và trả lại khách hàng (đã hỏi riêng) không đưa vào câu tiền mặt
    tm = sorted((p for p in d["tien_mat"] if not (p["du"] and all(t[:3] in ("334", "338", "131") for t in p["du"]))), key=lambda p: p["ngay"])
    them("D", "Giải trình các khoản chi bằng tiền mặt giá trị lớn", sum(p["tong"] for p in tm), "Số tiền trên phiếu (gồm thuế nếu có)",
         "Phiếu chi, hóa đơn, chứng từ chuyển khoản nếu có, bảng lương",
         (("Số phiếu", "Ngày", "TK đối ứng", "Số tiền", "Nội dung"), [(p["ct"], p["ngay"], ", ".join(sorted(p["du"])), p["tong"], p["nd"]) for p in tm], (3,), None))
    them("D", "Cung cấp chứng từ thanh toán không dùng tiền mặt khi mua nhiều hóa đơn cùng ngày của một người bán",
         sum(c["gt"] + c["thue"] for c in d["cum"]), GOM, "Ủy nhiệm chi, giấy báo nợ, sao kê có xác nhận ngân hàng",
         (("Ngày mua", "MST người bán", "Người bán", "Số hóa đơn", "Chưa thuế", "Thuế GTGT", "Tổng thanh toán"),
          [(c["ngay"], c["mst"], ten.get(c["mst"], ""), c["n"], c["gt"], c["thue"], c["gt"] + c["thue"]) for c in d["cum"]], (4, 5, 6), None))
    bt = {m: v for m, v in kq2["ncc_trang_thai"].items() if "đã hoàn thành thủ tục" not in v["trang_thai"]}
    dong = [(m, ten.get(m) or bt[m]["ten"], bt[m]["trang_thai"], x["so"], x["ngay"], x["gt"], x.get("thue", 0)) for m in bt
            for x in sorted((y for y in hoa_don if y["mst"] == m), key=lambda y: y["ngay"])]
    them("D", "Chứng minh giao dịch mua với người bán hiện không còn hoạt động bình thường theo thông tin đăng ký thuế", sum(x[5] for x in dong), CHUA,
         "Hợp đồng, giao nhận, vận chuyển, thanh toán qua ngân hàng",
         (("MST", "Người bán", "Trạng thái đăng ký thuế", "Số hóa đơn", "Ngày", "Chưa thuế", "Thuế GTGT"), dong, (5, 6),
          "Trạng thái theo thông tin tra cứu tại thời điểm lập, không phải tại ngày hóa đơn."))
    g = collections.defaultdict(float)
    for x in hoa_don:
        g[x["mst"]] += x["gt"]
    tong = sum(g.values())
    top = sorted(g.items(), key=lambda x: -x[1])[:5]
    them("D", "Trình bày quan hệ với 5 người bán lớn nhất: cơ sở lựa chọn, giá mua, giao nhận, quan hệ liên kết", sum(v for _, v in top), CHUA,
         "Hợp đồng nguyên tắc, báo giá, giao nhận, đối chiếu công nợ",
         (("MST", "Người bán", "Giá trị mua", "Tỷ trọng (%)"), [(m, ten.get(m, ""), v, round(v / tong * 100, 2)) for m, v in top] if tong else [], (2,), None))
    som = collections.defaultdict(float)
    for x in d["so_mua"]:
        if x["ngay"] and x.get("ghi") and x["ghi"] < x["ngay"]:
            som[(x["so"], x["hd"], x["ghi"], x["ngay"], x["ncc"])] += x["gt"]
    them("C", "Giải trình các lần ghi nhập, ghi nhận mua trước ngày lập hóa đơn (khoản từ 10 triệu đồng)", sum(v for v in som.values() if v >= 10_000_000), CHUA,
         "Phiếu nhập kho, giao nhận, vận chuyển",
         (("Chứng từ", "Số hóa đơn", "Ngày ghi", "Ngày hóa đơn", "Người bán", "Giá trị"), [k + (v,) for k, v in sorted(som.items(), key=lambda x: x[0][2]) if v >= 10_000_000], (5,), None))
    tk112 = sorted({t for l in nkc for t in (l["tk"], l["du"]) if t.startswith("112") and len(t) > 3})
    them("D", "Cung cấp sao kê toàn bộ tài khoản ngân hàng có xác nhận của ngân hàng", None, KHAC, "Sao kê từng tài khoản trong kỳ",
         (("Tài khoản kế toán", "Kỳ"), [(t, f"{ky[0]}-{ky[-1]}") for t in tk112 or ["112"]], (), None))
    # E
    luong = [p for p in d["tien_mat"] if p["du"] and all(t[:2] in ("62", "64") for t in p["du"]) and "lương" in p["nd"].lower()]
    them("E", "Giải trình phiếu chi tiền mặt ghi chi lương thẳng vào chi phí, không qua tài khoản 334", sum(p["tong"] for p in luong), "Số tiền trên phiếu",
         "Bảng lương, danh sách và chữ ký người nhận, quy chế chi lương, tờ khai thuế TNCN",
         (("Số phiếu", "Ngày", "TK ghi Nợ", "Số tiền", "Nội dung"), [(p["ct"], p["ngay"], ", ".join(p["du"]), p["tong"], p["nd"]) for p in luong], (3,), None))
    for pl in sorted({str(r["Phụ lục"]) for r in kq2["bao_hiem"]}):
        ds = [r for r in kq2["bao_hiem"] if str(r["Phụ lục"]) == pl]
        them("E", f"Cung cấp hồ sơ của người lao động trên phụ lục {pl}: {ds[0]['Dấu hiệu']}", sum(N.loc_so(r["Thu nhập chịu thuế tại công ty"]) for r in ds),
             "Thu nhập chịu thuế", "Hợp đồng, chấm công, bảng lương có chữ ký, chứng từ chi trả, cam kết, hồ sơ bảo hiểm",
             (("Năm", "Họ và tên", "MST cá nhân", "Số CCCD", "Thu nhập chịu thuế"),
              [(r["Năm"], r["Họ và tên"], str(r["MST"]), str(r["CCCD"]), r["Thu nhập chịu thuế tại công ty"]) for r in ds], (4,), None))
    them("E", "Xác nhận lại thông tin định danh của người lao động chưa thống nhất", None, KHAC, "Căn cước, đăng ký mã số thuế, hợp đồng lao động",
         (("Năm", "Họ và tên trên quyết toán", "MST", "Số CCCD", "Thu nhập chịu thuế"),
          [(r["Năm"], r["Họ và tên (quyết toán)"], str(r.get("MST (quyết toán)")), str(r.get("CCCD (quyết toán)")), r.get("Thu nhập chịu thuế")) for r in kq2["dinh_danh"]], (), None))
    # F
    lai = [(l["y"], l["gs"], l["ct"], l["no"] or -l["co"], l["dg"]) for l in nkc
           if l["tk"].startswith("635") and (l["no"] or l["co"]) and not l["du"].startswith("911")]
    them("F", "Cung cấp hồ sơ vay và giải trình chi phí tài chính: mục đích vay, lãi suất, tiến độ góp vốn", sum(x[3] for x in lai),
         "Chi phí tài chính thuần TK 635", "Hợp đồng vay, khế ước, sao kê, chứng từ góp vốn",
         (("Năm", "Ngày", "Chứng từ", "Số tiền (số âm là ghi giảm)", "Nội dung"), lai, (3,), None))
    for q in h.tc.get("cau_hoi_rieng", []):
        them(q.get("nhom", "F"), q["noi_dung"], q.get("so_tien"), q.get("cach_hieu", KHAC), q.get("chung_tu", ""),
             (("Nội dung",), [(x,) for x in q.get("dong", [q["noi_dung"]])], (), None))
    return ra


def o(ws, r, c, v, dam=False, nen=None, mau="000000", co=10, nghieng=False, giua=False, vien=True):
    x = ws.cell(r, c, v)
    x.font = Font(name=F, size=co, bold=dam, color=mau, italic=nghieng)
    x.alignment = Alignment(wrap_text=True, vertical="center" if giua else "top", horizontal="center" if giua else None)
    if vien:
        x.border = KHUNG
    if nen:
        x.fill = PatternFill("solid", fgColor=nen)
    if isinstance(v, (int, float)) and abs(v) >= 1000:
        x.number_format = "#,##0;-#,##0"
    if hasattr(v, "year"):
        x.number_format = "dd/mm/yyyy"
    return x


def gop(ws, r, text, cot, cao=None, **kw):
    o(ws, r, 1, text, vien=False, **kw)
    if cot > 1:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cot)
    if cao:
        ws.row_dimensions[r].height = cao


def _sheet_nhom(wb, ten, tieu_de, cac_cau):
    ws = wb.create_sheet(ten)
    K = max(len(b[0]) for c in cac_cau for b in c["bang"])
    rong = [9] + [8] * K
    for q in cac_cau:
        for cot, dong, _, _ in q["bang"]:
            for i in range(len(cot)):
                if len(cot) == K or i < len(cot) - 1:
                    dai = max([len(str(cot[i]))] + [min(len(str(r[i] or "")), 60) for r in dong])
                    rong[i + 1] = max(rong[i + 1], min(50, dai + 3))
    for i, w in enumerate(rong + [34, 20], 1):
        ws.column_dimensions[L(i)].width = w
    cuoi = K + 3
    gop(ws, 1, tieu_de, cuoi, 24, dam=True, co=13, mau="1F4E78")
    r = 3
    for phan, q in enumerate(cac_cau, 1):
        q["sheet"], q["dong_dau"], n = ten, r, 0
        gop(ws, r, f"PHẦN {phan} - CÂU {q['so']}. {q['noi_dung']}", cuoi, 15 * (1 + len(q["noi_dung"]) // 110) + 6, dam=True, mau="FFFFFF")
        ws.cell(r, 1).fill = PatternFill("solid", fgColor="1F4E78")
        r += 1
        for cot, dong, tong, ghi_chu in q["bang"]:
            k = len(cot)
            if ghi_chu:
                gop(ws, r, ghi_chu, cuoi, 18, nghieng=True)
                r += 1

            def hang(gt, **kw):
                day = list(gt[:k + 1]) + [None] * (K - k) + list(gt[k + 1:])
                for c, v in enumerate(day, 1):
                    o(ws, r, c, v, **kw)
                if k < K:
                    ws.merge_cells(start_row=r, start_column=k + 1, end_row=r, end_column=K + 1)

            hang(("Mã dòng",) + tuple(cot) + ("Giải trình của công ty", "Chứng từ kèm theo"), dam=True, nen="D9E1F2", giua=True)
            r += 1
            d0 = r
            for row in dong:
                n += 1
                hang((f"{q['so']}.{n}",) + tuple(row) + (None, None))
                dai = max([len(v) / max(rong[i + 1] * 1.1, 8) for i, v in enumerate(row) if isinstance(v, str)] or [0])
                if dai > 1:
                    ws.row_dimensions[r].height = 14 * min(6, math.ceil(dai))
                r += 1
            if tong:
                hang(("Cộng",) + tuple(f"=SUM({L(i + 2)}{d0}:{L(i + 2)}{r-1})" if i in tong else None for i in range(k)) + (None, None), dam=True)
                for i in tong:
                    ws.cell(r, i + 2).number_format = "#,##0;-#,##0"
                r += 1
            r += 1
        q["so_dong"] = n
        r += 1


def dung(h, d, xuat):
    cau = cau_hoi(h, d)
    if d.get("mo_rong"):
        import mo_rong
        # hóa đơn đã hủy, bị thay thế đã có câu riêng: bỏ khỏi câu "chỉ có trên bảng kê"
        loai = {(e["x"]["so"], e["x"]["mst"]) for e in d["mo_rong"]["ex"]}
        d["chi_bang_ke"] = [x for x in d["chi_bang_ke"] if (x["so"], x["mst"]) not in loai]
        cau = mo_rong.cau_hoi(h, d["mo_rong"]) + cau_hoi(h, d)
    wb = openpyxl.Workbook()
    hd = wb.active
    hd.title = "Huong_dan"
    ch = wb.create_sheet("Danh_muc_cau_hoi")
    cau.sort(key=lambda q: q["nhom"])
    for i, q in enumerate(cau, 1):
        q["so"] = i
    for k, (ten, tieu_de) in NHOM.items():
        ds = [q for q in cau if q["nhom"] == k]
        if ds:
            _sheet_nhom(wb, ten, tieu_de, ds)
    for i, w in enumerate((6, 28, 80, 20, 28, 40, 18, 40, 22), 1):
        ch.column_dimensions[L(i)].width = w
    gop(ch, 1, f"DANH MỤC NỘI DUNG ĐỀ NGHỊ GIẢI TRÌNH - {h.ten} - MST {h.mst} - kỳ {h.ky[0]}-{h.ky[-1]}", 9, 30, dam=True, co=12)
    for c, t in enumerate(("Câu", "Nhóm", "Nội dung đề nghị giải trình", "Số tiền liên quan (đồng)", "Cách hiểu số tiền", "Chứng từ đề nghị cung cấp",
                           "Xem tại", "Giải trình của công ty", "Chứng từ kèm theo"), 1):
        o(ch, 3, c, t, True, "1F4E78", mau="FFFFFF", giua=True)
    for i, q in enumerate(cau):
        r = 4 + i
        for c, v in enumerate((q["so"], NHOM[q["nhom"]][1].capitalize(), q["noi_dung"], round(q["so_tien"]) if q["so_tien"] is not None else "Xem chi tiết",
                               q["cach_hieu"], q["chung_tu"], f"{q['sheet'][0]} - câu {q['so']}", None, None), 1):
            o(ch, r, c, v)
        ch.cell(r, 7).hyperlink = f"#'{q['sheet']}'!A{q['dong_dau']}"
        ch.row_dimensions[r].height = 15 * max(2, 1 + len(q["noi_dung"]) // 85) + 4
    ch.freeze_panes, ch.print_title_rows = "A4", "3:3"
    hd.column_dimensions["A"].width = 110
    for r, (text, kw) in enumerate((
            ("PHỤ LỤC NỘI DUNG ĐỀ NGHỊ GIẢI TRÌNH", dict(dam=True, co=14)), (f"{h.ten} - Mã số thuế {h.mst} - Kỳ {h.ky[0]}-{h.ky[-1]}", dict(dam=True, co=12)),
            (None, {}), ("Cách trả lời", dict(dam=True)),
            ("1. Sheet Danh_muc_cau_hoi: trả lời tóm tắt từng câu.", {}),
            ("2. Chi tiết nằm ở các sheet theo nội dung, chia phần theo câu: giải trình từng dòng, giữ nguyên cột \"Mã dòng\".", {}),
            ("3. Đặt tên tệp chứng từ theo mã dòng và ghi vào cột \"Chứng từ kèm theo\".", {}),
            ("4. Nếu số của công ty khác, ghi số của công ty và chứng từ chứng minh; không sửa số trong bảng.", {}),
            ("5. Một chứng từ có thể xuất hiện ở nhiều câu; số tiền giữa các câu không cộng với nhau.", {}), (None, {}),
            ("Số liệu lấy từ hóa đơn điện tử, hồ sơ khai thuế và sổ kế toán công ty cung cấp. Đây là đề nghị làm rõ, chưa phải kết luận về nghĩa vụ thuế.", {}),
            ("Tệp có thông tin cá nhân của người lao động: chỉ người được công ty phân công mới được sử dụng.", {})), 1):
        o(hd, r, 1, text, vien=False, **kw)
    for ws in wb.worksheets:
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        if ws.title[1:2] == "_":
            ws.freeze_panes = "B2"
            ws.oddFooter.center.text = f"MST {h.mst} - &A - trang &P/&N"
    wb.save(xuat)
    return cau
