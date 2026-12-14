"""Các câu hỏi lấy thẳng từ dữ liệu mà bộ lập bản gửi chưa có: bảo hiểm trên 05-1, doanh thu, số dư công nợ,
hóa đơn lệch tiền, hồ sơ vay, tài sản cố định. Không có số liệu viết sẵn; không có dữ liệu thì không sinh câu.

Trả [dict(ten_sheet, nhom, noi_dung, so_tien, cach_hieu, chung_tu, cot, dong, rong)] cho bo_sung_ncc_tncn.py ghi.
"""
import collections
import datetime as dt

from kq2_chung import K1, tv

LD = "Lao động, tiền lương và thuế thu nhập cá nhân"
DT = "Doanh thu, hợp đồng, công nợ"


def khong_bao_hiem(d):
    dong = []
    for y in d.ky:
        k = d.qtt_tncn(y)
        if not k:
            continue
        for x in K1.nld_tncn(k[1])[1]:
            if x["Nguon_BK"] == "05-1" and not x.get("BH_duoc_tru") and x.get("Tong_TNCT"):
                dong.append([str(y), x["Ho_ten"], x.get("MST_CN") or "", x.get("CCCD") or "", round(x["Tong_TNCT"]), None, None])
    if not dong:
        return None
    nam = sorted({r[0] for r in dong})
    return dict(ten_sheet="J_Bao_hiem_NLD", nhom=LD,
                noi_dung=(f"Giải trình người lao động trên phụ lục 05-1 không có khoản bảo hiểm được trừ ({len(dong)} lượt người, các năm "
                          f"{', '.join(nam)}): có thực tế làm việc không, lý do không tham gia bảo hiểm."),
                so_tien=sum(r[4] for r in dong), cach_hieu="Thu nhập chịu thuế",
                chung_tu="Hợp đồng lao động, bảng chấm công, bảng lương có chữ ký, chứng từ chi trả, danh sách đóng bảo hiểm",
                cot=["Năm", "Họ và tên", "MST cá nhân", "Số CCCD", "Thu nhập chịu thuế", "Giải trình của công ty", "Chứng từ kèm theo"],
                dong=dong, rong=(10, 8, 30, 16, 18, 18, 44, 30))


def _tk(d):
    return {k: v for k, v in d.to_khai_gtgt.items() if k[0] in d.ky}


def doanh_thu(d):
    tk, dong = _tk(d), []
    for y in d.ky:
        bc = d.bc(y, "KQKD", "01")
        q = [tk[(y, i)] for i in range(1, 5) if (y, i) in tk]
        if bc is None or len(q) < 4:
            continue
        v = sum(tv.so_tien(x.get("ct34")) for x in q)
        if abs(bc - v) > 1000:
            dong.append([f"Năm {y}", "Báo cáo tài chính [01] so tờ khai [34]", round(bc), round(v), round(bc - v), None, None])
    ban = [x for x in d.hddt if x["chieu"] == "BAN"]
    dau = min((x["ngay"] for x in ban), default=None)
    theo = collections.defaultdict(float)
    for x in ban:
        theo[(x["ngay"].year, (x["ngay"].month - 1) // 3 + 1)] += x["gt"]
    for k, x in sorted(tk.items()):
        if dau is None or k not in theo or (dau - dt.date(k[0], 3 * k[1] - 2, 1)).days > 15:
            continue
        v = tv.so_tien(x.get("ct34"))
        if abs(theo[k] - v) > 1000:
            dong.append([f"Q{k[1]}/{k[0]}", "Hóa đơn điện tử bán ra so tờ khai [34]", round(theo[k]), round(v), round(theo[k] - v), None, None])
    if not dong:
        return None
    return dict(ten_sheet="K_Doanh_thu_doi_chieu", nhom=DT,
                noi_dung="Giải trình chênh lệch doanh thu giữa báo cáo tài chính, hóa đơn điện tử bán ra và chỉ tiêu [34] trên tờ khai thuế GTGT",
                so_tien=sum(abs(r[4]) for r in dong), cach_hieu="Tổng chênh lệch tuyệt đối, chưa gồm thuế GTGT",
                chung_tu="Hóa đơn bán ra, sổ cái TK 511, tờ khai bổ sung nếu có, bảng đối chiếu",
                cot=["Kỳ", "Nội dung đối chiếu", "Số thứ nhất", "Tờ khai [34]", "Chênh lệch", "Giải trình của công ty", "Chứng từ kèm theo"],
                dong=dong, rong=(10, 12, 46, 18, 18, 18, 44, 30))


def cong_no(d):
    ten = {"131": ("Khách hàng còn nợ (dư Nợ 131)", "Khách hàng trả tiền trước (dư Có 131)"),
           "331": ("Trả trước người bán (dư Nợ 331)", "Còn phải trả người bán (dư Có 331)")}
    dong = []
    for y in d.ky:
        for tk, nhan in ten.items():
            ck = d.so_tk.get(y, {}).get(tk, {}).get("ck")
            for i, n in enumerate(nhan):
                if ck and ck[i] > 1000:
                    dong.append([str(y), n, round(ck[i]), None, None])
    if not dong:
        return None
    cuoi = max(r[0] for r in dong)
    return dict(ten_sheet="L_So_du_cong_no", nhom=DT,
                noi_dung=("Cung cấp chi tiết theo từng đối tượng và tuổi nợ của số dư phải thu, người mua trả trước, trả trước người bán, "
                          "phải trả người bán cuối các năm; đối chiếu công nợ và chứng từ thanh toán sau kỳ."),
                so_tien=sum(r[2] for r in dong if r[0] == cuoi), cach_hieu=f"Cộng các số dư cuối năm {cuoi}",
                chung_tu="Sổ chi tiết công nợ theo đối tượng, biên bản đối chiếu, hợp đồng, chứng từ thanh toán",
                cot=["Năm", "Chỉ tiêu", "Số dư cuối năm", "Giải trình của công ty", "Chứng từ kèm theo"], dong=dong, rong=(10, 8, 44, 20, 44, 30))


def lech_tien(d):
    dong = []
    for chieu, nhan in (("MUA", "Mua vào"), ("BAN", "Bán ra")):
        a = [dict(x) for x in d.hddt if x["chieu"] == chieu]
        quy = {(x["nam"], (x["ngay"].month - 1) // 3 + 1) for x in a}
        b = [dict(x) for x in d.bang_ke if x["chieu"] == chieu and (x["nam"], (x["ngay"].month - 1) // 3 + 1) in quy]
        for bk, hd in tv.ghep_hoa_don(a, b)["lech_tien"]:
            dong.append([nhan, bk["so"], bk["ngay"], bk["mst"], bk["ten"], round(hd["gt"]), round(bk["gt"]), round(hd["gt"] - bk["gt"]), None, None])
    if not dong:
        return None
    return dict(ten_sheet="M_Hoa_don_lech_tien", nhom="Thuế giá trị gia tăng và hóa đơn",
                noi_dung="Giải trình hóa đơn cùng số, cùng mã số thuế nhưng khác giá trị giữa hóa đơn điện tử và bảng kê",
                so_tien=sum(abs(r[7]) for r in dong), cach_hieu="Tổng chênh lệch tuyệt đối, chưa gồm thuế GTGT",
                chung_tu="Hóa đơn gốc, hóa đơn điều chỉnh, bảng kê, sổ chi tiết",
                cot=["Chiều", "Số hóa đơn", "Ngày", "MST", "Tên đối tác", "Theo hóa đơn điện tử", "Theo bảng kê", "Chênh lệch",
                     "Giải trình của công ty", "Chứng từ kèm theo"], dong=dong, rong=(10, 10, 14, 14, 16, 46, 18, 18, 16, 36, 26))


def ho_so_vay(d):
    dong = []
    for y in d.ky:
        v = d.bc(y, "CDKT", "316")
        if v:
            lai = sum(l["no"] - l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("635") and not l["du"].startswith("911"))
            dong.append([str(y), round(v), round(lai) if y in d.nam_nkc else None, None, None])
    if not dong:
        return None
    them = ""
    if len(dong) >= 3 and len({r[1] for r in dong}) == 1 and not any(r[2] for r in dong):
        tien = f"{dong[0][1]:,.0f}".replace(",", ".")
        them = (f" Số dư {tien} đồng không thay đổi từ năm {dong[0][0]} đến năm {dong[-1][0]} và không ghi chi phí lãi: giải trình có thỏa thuận không tính lãi "
                "không; quan hệ giữa bên cho vay với công ty, chủ sở hữu; đây là khoản vay, vốn góp hay tiền cá nhân ứng cho công ty; thời hạn và kế hoạch trả.")
    return dict(ten_sheet="N_Ho_so_vay", nhom="Lãi vay, tài sản và nội dung khác",
                noi_dung=("Cung cấp hồ sơ khoản vay và nợ thuê tài chính trên báo cáo tài chính: bên cho vay, mục đích, lãi suất, chứng từ nhận và trả; "
                          "lý do không ghi chi phí lãi vay (nếu không ghi); tiến độ góp vốn điều lệ." + them),
                so_tien=dong[-1][1], cach_hieu=f"Số dư vay cuối năm {dong[-1][0]}", chung_tu="Hợp đồng vay, khế ước, sao kê, chứng từ góp vốn",
                cot=["Năm", "Vay và nợ thuê tài chính [316]", "Chi phí lãi trên TK 635", "Giải trình của công ty", "Chứng từ kèm theo"],
                dong=dong, rong=(10, 8, 28, 22, 44, 30))


def tai_san(d):
    kh = collections.defaultdict(float)
    for l in d.nkc:
        if l["tk"].startswith("214") and l["co"]:
            kh[l["y"]] += l["co"]
    if not kh:
        return None
    dong = [[str(y), round(v), None, None] for y, v in sorted(kh.items())]
    return dict(ten_sheet="O_Tai_san_khau_hao", nhom="Lãi vay, tài sản và nội dung khác",
                noi_dung="Cung cấp danh mục tài sản cố định, hồ sơ mua và đưa vào sử dụng, bảng tính khấu hao đã tính vào chi phí",
                so_tien=sum(r[1] for r in dong), cach_hieu="Khấu hao ghi trên sổ (Có TK 214)",
                chung_tu="Hóa đơn, hợp đồng mua, biên bản bàn giao, thẻ tài sản, bảng phân bổ khấu hao",
                cot=["Năm", "Khấu hao trong năm", "Giải trình của công ty", "Chứng từ kèm theo"], dong=dong, rong=(10, 8, 22, 50, 30))


def _cau(ten_sheet, nhom, noi_dung, so_tien, cach_hieu, chung_tu, cot, dong, rong):
    if not dong:
        return None
    return dict(ten_sheet=ten_sheet, nhom=nhom, noi_dung=noi_dung, so_tien=so_tien, cach_hieu=cach_hieu, chung_tu=chung_tu,
                cot=cot + ["Giải trình của công ty", "Chứng từ kèm theo"], dong=[r + [None, None] for r in dong], rong=(10,) + rong + (40, 26))


def ho_so_con_thieu(d):
    dong = [["Sổ kế toán (nhật ký chung, sổ cái, sổ chi tiết)", str(y)] for y in d.ky if y not in d.nam_nkc]
    dong += [["Báo cáo tài chính kèm bảng cân đối số phát sinh", str(y)] for y in d.ky if y not in d.bctc]
    nam = f"{d.ky[0]}-{d.ky[-1]}"
    for khoa, ten in (("chi_phi", "Bảng tập hợp chi phí, giá thành theo hợp đồng, đơn hàng"), ("so_mua", "Sổ chi tiết mua hàng theo người bán, mặt hàng"),
                      ("ton_kho", "Sổ nhập, xuất, tồn kho theo số lượng và giá trị; biên bản kiểm kê")):
        if not d.h.nguon.get(khoa):
            dong.append([ten, nam])
    return _cau("Q1_Ho_so_thieu", "Lãi vay, tài sản và nội dung khác", "Cung cấp bổ sung sổ sách, tài liệu còn thiếu theo danh mục; trường hợp không có thì nêu lý do.",
                None, "Danh mục hồ sơ", "Bản sao có đóng dấu hoặc tệp điện tử", ["Tài liệu", "Năm"], dong, (80, 14))


def chu_so_huu(d):
    ten = d.h.ten.upper()
    if not any(k in ten for k in ("MTV", "MỘT THÀNH VIÊN", "TƯ NHÂN")):
        return None
    dong = [["Họ tên, số căn cước, mã số thuế của chủ sở hữu trong từng giai đoạn"], ["Chủ sở hữu có trực tiếp điều hành, giữ chức danh gì"],
            ["Tiền lương, tiền công, phụ cấp, thưởng đã chi cho chủ sở hữu theo từng năm và tài khoản hạch toán"],
            ["Tiền chủ sở hữu cho công ty vay, ứng hoặc góp vốn và chứng từ"]]
    return _cau("Q2_Chu_so_huu", LD, "Xác nhận chủ sở hữu, việc trực tiếp điều hành và các khoản đã chi cho chủ sở hữu.", None, "Nội dung cần xác nhận",
                "Giấy chứng nhận đăng ký doanh nghiệp, quyết định bổ nhiệm, bảng lương, chứng từ chi", ["Nội dung"], dong, (90,))


def xac_nhan_mst(d):
    """Người bán chưa đối chiếu được mã số thuế: đề nghị công ty xác nhận (không nêu lý do nội bộ)."""
    db = d.danh_ba
    if db is None:
        return None
    g = {}
    for x in d.bang_ke:
        if x["chieu"] == "MUA" and x["mst"] and x["mst"] not in db:
            o = g.setdefault(x["mst"], dict(mst=x["mst_hien"], ten=x["ten"], n=0, gt=0.0, nam=set()))
            o["n"] += 1
            o["gt"] += x["gt"]
            o["nam"].add(x["ngay"].year)
    dong = [[o["mst"], o["ten"], ", ".join(map(str, sorted(o["nam"]))), o["n"], round(o["gt"])] for o in sorted(g.values(), key=lambda o: -o["gt"])]
    return _cau("Q3_Xac_nhan_MST", "Thanh toán và người bán", "Xác nhận đúng mã số thuế, tên, địa chỉ của các người bán theo danh sách và cung cấp hóa đơn gốc; "
                "trường hợp ghi sai trên bảng kê thì nêu số đúng.", sum(r[4] for r in dong), "Giá trị mua chưa thuế trên bảng kê",
                "Hóa đơn gốc, hợp đồng, chứng từ thanh toán", ["MST ghi trên bảng kê", "Tên người bán", "Năm", "Số hóa đơn", "Giá trị chưa thuế"], dong,
                (18, 56, 16, 11, 18))


def tat_ca(d):
    return [q for q in (f(d) for f in (doanh_thu, lech_tien, cong_no, khong_bao_hiem, ho_so_vay, tai_san, ho_so_con_thieu, chu_so_huu, xac_nhan_mst)) if q]
