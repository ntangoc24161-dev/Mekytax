"""Hai sheet Boc_tach_TNDN và Boc_tach_Cau_thanh. Một danh sách dòng chứng từ là nguồn cho cả hai. Mọi số lấy từ nguồn của hồ sơ."""
import collections
import re

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

import nguon as N

CAO, GT, CHO = "Khả năng cao", "Cần giải trình", "Chờ dữ liệu"
MUC = (CAO, GT, CHO)
GV, BH, QL, TC, CX, XD, B4 = ("Giá vốn hàng bán", "Chi phí bán hàng", "Chi phí quản lý doanh nghiệp", "Chi phí tài chính", "Chưa tách được mục",
                             "XDCB dở dang (chưa vào chi phí)", "Chi phí khác 811 (xem đã loại ở B4 chưa)")
QLKD = "Chi phí quản lý kinh doanh"
CHI_PHI = (GV, BH, QL, TC, CX)


def muc_chi_phi(che_do):
    """Mục theo cách công ty kê khai: Thông tư 133 chỉ có một mục quản lý kinh doanh (TK 642)."""
    return (GV, QLKD, TC, CX) if che_do == "TT133" else CHI_PHI
THU_TU = CHI_PHI + (XD, B4)
NEN = {CAO: "FCE4D6", GT: "FFF2CC", CHO: "E7E6E6"}
F = "Times New Roman"
VIEN = Side(style="thin", color="BFBFBF")
KHUNG = Border(left=VIEN, right=VIEN, top=VIEN, bottom=VIEN)


def muc_tk(tk, che_do="TT200"):
    """(mục chi phí, kiểu dòng chảy): '156' hàng hóa qua kho, '152' vật tư qua kho, 'dd' qua dở dang, 'tt' thẳng chi phí, '' không vào chi phí."""
    if tk[:3] == "156":
        return GV, "156"
    if che_do == "TT133" and tk.startswith("642"):
        return QLKD, "tt"
    if tk[:3] in ("152", "153"):
        return GV, "152"
    if tk[:3] in ("621", "622", "627", "154"):
        return GV, "dd"
    for dau, muc in (("632", GV), ("641", BH), ("642", QL), ("635", TC)):
        if tk.startswith(dau):
            return muc, "tt"
    if tk[:3] in ("241", "211"):
        return XD, ""
    if tk.startswith("811"):
        return B4, ""
    return CX, ""


def ty_le(so_cai, ky):
    """Từ sổ cái: vật tư 152, dở dang 154, hàng hóa 156; mỗi năm (đã ra, đầu + phát sinh Nợ)."""
    def lay(y, tk):
        t = so_cai[y].get(tk) or {}
        dk, cs = t.get("dk") or (0, 0), t.get("cs") or (0, 0)
        return cs[1], dk[0] + cs[0]
    return {y: lay(y, "152") for y in ky}, {y: lay(y, "154") for y in ky}, {y: lay(y, "156") for y in ky}


def he_so(ky, nam_mua, kieu, s, w, g=None):
    """Công thức (chuỗi Excel) tỷ lệ giá trị mua năm `nam_mua` đi vào chi phí từng năm. s, w: {năm: ô tỷ lệ}."""
    ra = {y: "0" for y in ky}
    if kieu == "tt":
        ra[nam_mua] = "1"
    elif kieu == "156":  # hàng hóa: xuất bán là vào giá vốn, không qua dở dang
        con = "1"
        for y in [y for y in ky if y >= nam_mua]:
            ra[y] = f"{con}*{g[y]}"
            con = f"{con}*(1-{g[y]})"
    elif kieu in ("152", "dd"):
        con_kho, do_dang = "1", None
        for y in [y for y in ky if y >= nam_mua]:
            if kieu == "152":
                moi = f"{con_kho}*{s[y]}"
                do_dang = moi if do_dang is None else f"({do_dang}+{moi})"
                con_kho = f"{con_kho}*(1-{s[y]})"
            elif y == nam_mua:
                do_dang = "1"
            ra[y] = f"{do_dang}*{w[y]}"
            do_dang = f"{do_dang}*(1-{w[y]})"
    return ra


def chi_tiet(h, d):
    """Danh sách dòng chứng từ, mỗi chứng từ chỉ ở một nhóm (mức cao xếp trước)."""
    nkc, kq2, ky = d["nkc"], d["kq2"], h.ky
    tk = N.tach_tai_khoan(nkc)
    mua = collections.OrderedDict()
    for x in d["so_mua"]:
        m = mua.setdefault((x["y"], x["so"]), dict(gt=0, hd=[], ten=[], mst=x["mst"], ncc=x["ncc"], ngay=x["ngay"]))
        m["gt"] += x["gt"]
        m["hd"].append(x["hd"])
        m["ten"].append(x["ten"])
    ra, da_dung, trung = [], set(), collections.Counter()

    def them(muc, nhom, y, ct, taikhoan, gia, ghi, ten="", mst="", ngay=None, hd="", noi_dung="", muc_cp=None):
        mc, kieu = muc_tk(taikhoan, h.cfg.get("che_do", "TT200")) if muc_cp is None else (muc_cp, "")
        if y in ky and round(gia):
            ra.append(dict(muc=muc, nhom=nhom, y=y, ct=ct, hd=hd, mst=mst, ten=ten, tk=taikhoan, mc=mc, kieu=kieu, gt=round(gia),
                           ghi=ghi, ngay=ngay, noidung=noi_dung))

    def chung_tu(muc, nhom, key, ghi, gia=None, noi_dung=None, tai=None):
        if key in da_dung:
            trung[nhom] += 1
            return
        m, a = mua.get(key), tk.get(key)
        tong = gia if gia is not None else (m["gt"] if m else sum(a.values()) if a else 0)
        if not tong:
            return
        da_dung.add(key)
        phan = {tai: 1.0} if tai else {t: v / sum(a.values()) for t, v in a.items()} if a and sum(a.values()) else {"?": 1.0}
        for t, p in phan.items():
            them(muc, nhom, key[0], key[1], t, tong * p, ghi, m["ncc"] if m else "", m["mst"] if m else "", m["ngay"] if m else None,
                 ", ".join(sorted(set(m["hd"])))[:40] if m else "", noi_dung or ("; ".join(m["ten"])[:600] if m else ""))

    # 1. Khả năng cao
    for p in d["tien_mat"]:
        if not (p["thue"] or any(t[:3] in ("152", "153", "156") for t in p["du"])):
            continue
        key = (p["y"], p["ct"])
        da_dung.add(key)
        m = mua.get(key)
        for t, v in (p["du"] or {"?": p["tong"]}).items():
            them(CAO, "Mua hàng, dịch vụ trả tiền mặt đạt ngưỡng", p["y"], p["ct"], t, v,
                 "Điều kiện thanh toán không dùng tiền mặt. Cần: phiếu chi, hóa đơn, chứng từ chuyển khoản nếu có",
                 m["ncc"] if m else "", m["mst"] if m else "", p["ngay"], "", p["nd"])

    # 2. Cần giải trình
    bat_thuong = {m: v for m, v in kq2["ncc_trang_thai"].items() if "đã hoàn thành thủ tục" not in v["trang_thai"]}
    for key, m in sorted(mua.items()):
        if m["mst"] in bat_thuong:
            chung_tu(GT, "Người bán trạng thái đăng ký thuế bất thường", key,
                     "Hóa đơn trước ngày đổi trạng thái không mặc nhiên bị loại. Cần: hợp đồng, giao nhận, thanh toán qua ngân hàng")
    kho, ten_vt = collections.defaultdict(float), {}
    for r in kq2["khong_qua_kho"]:
        k = (int(r["Năm"]), str(r["Chứng từ"]))
        kho[k] += N.loc_so(r["Giá trị"])
        ten_vt[k] = str(r.get("Mặt hàng") or "")
    for k, gia in sorted(kho.items()):
        chung_tu(GT, "Mua vật tư không qua kho", k, "Chỉ lấy phần mã vật tư. Cần: giao nhận, nơi sử dụng, hợp đồng nhận vật tư", gia, ten_vt[k])
    ghi_thang = collections.OrderedDict()  # chỉ cộng dòng Nợ 154 đúng điều kiện, không lấy cả phiếu (phiếu gộp có thể kèm lương)
    for l in nkc:
        # Thông tư 133 tập hợp thẳng TK 154 từ 152, 334, 214 là bình thường: chỉ xét khoản từ mua ngoài, không qua kho
        if l["no"] and l["tk"].startswith("154") and (l["du"][:3] in ("331", "111", "112") if h.cfg.get("che_do") == "TT133" else l["du"][:3] not in ("621", "622", "627")):
            ghi_thang[(l["y"], l["ct"])] = ghi_thang.get((l["y"], l["ct"]), 0) + l["no"]
    for key, v in ghi_thang.items():
        chung_tu(GT, "Ghi thẳng chi phí dở dang TK 154", key, "Cần: hợp đồng, nghiệm thu, hợp đồng được phục vụ", v, tai="154")
    thang = collections.defaultdict(float)
    for l in nkc:
        if l["no"] and l["tk"].startswith("632") and l["du"][:3] not in ("154", "155", "156", "157"):
            thang[(l["y"], l["ct"], l["dg"], l["gs"], l["tk"])] += l["no"]
    for (y, ct, dg, ngay, t), v in sorted(thang.items(), key=lambda x: (x[0][0], x[0][1])):
        if (y, ct) in da_dung:
            trung["Giá vốn ghi thẳng TK 632"] += 1
            continue
        them(GT, "Giá vốn ghi thẳng TK 632", y, ct, t, v, "Cần: hợp đồng, doanh thu tương ứng", ngay=ngay, noi_dung=dg)
    for x in d["chi_bang_ke"]:
        them(GT, "Chỉ có trên bảng kê, không thấy hóa đơn điện tử", x["ngay"].year, "Bảng kê", "?", x["gt"],
             "Cần: hóa đơn gốc; xác định đã ghi vào chi phí nào", mst=x["mst"], ten=d["ten_theo_mst"].get(x["mst"], ""), ngay=x["ngay"], hd=x["so"], muc_cp=CX)
    for p in d["tien_mat"]:
        if p["du"] and all(t[:2] in ("62", "64") for t in p["du"]) and "lương" in p["nd"].lower():
            if (p["y"], p["ct"]) in da_dung:
                continue
            da_dung.add((p["y"], p["ct"]))
            for t, v in p["du"].items():
                them(GT, "Chi lương tiền mặt ghi thẳng chi phí, không qua TK 334", p["y"], p["ct"], t, v,
                     "Cần: bảng lương, người nhận, quyết toán TNCN, quy chế chi", ngay=p["ngay"], noi_dung=p["nd"])

    # tiền lương theo phụ lục 05: tách giá vốn / quản lý theo vế đối ứng của TK 334
    co334 = collections.defaultdict(lambda: collections.defaultdict(float))
    for l in nkc:
        if l["co"] and l["tk"].startswith("334") and l["du"][:2] in ("62", "64"):
            co334[l["y"]]["622" if l["du"][:3] in ("622", "627") else "6421"] += l["co"]

    def luong(muc, nhom, r, ghi):
        y = int(r["Năm"])
        tong = sum(co334[y].values())
        gia = N.loc_so(r["Thu nhập chịu thuế tại công ty"])
        a = round(gia * co334[y]["622"] / tong) if tong else 0
        for t, v in (("622", a), ("6421" if tong else "?", gia - a)):
            them(muc, nhom, y, str(r["Phụ lục"]), t, v, ghi, str(r["Họ và tên"]), str(r["MST"]), noi_dung="Tách theo cơ cấu đối ứng TK 334")

    khong_khop = {(str(r["Họ và tên (quyết toán)"]), int(r["Năm"])) for r in kq2["dinh_danh"] if "đứng tên" in str(r["Nội dung sai lệch"])}
    for r in kq2["bao_hiem"]:
        if (str(r["Họ và tên"]), int(r["Năm"])) in khong_khop:
            luong(GT, "Lao động có định danh không khớp", r, "Cần: hợp đồng, chấm công, chứng từ chi trả")

    # 3. Chờ dữ liệu
    cum = {(c["mst"], c["ngay"]) for c in d["cum"]}
    for key, m in sorted(mua.items()):
        if (m["mst"], m["ngay"]) in cum and key not in da_dung:
            chung_tu(CHO, "Hóa đơn cùng ngày đạt ngưỡng, chưa có sao kê", key, "Chỉ là rủi ro nếu không thanh toán qua ngân hàng. Cần: sao kê, ủy nhiệm chi")
    for y in ky:
        gap = (d["so_cai"][y].get("621", {}).get("cs") or (0, 0))[0] - (d["so_cai"][y].get("152", {}).get("cs") or (0, 0))[1]
        gap -= sum(r["gt"] for r in ra if r["y"] == y and r["tk"].startswith("621"))
        if gap > 0:
            them(CHO, "TK 621 lớn hơn xuất kho, chưa rõ chứng từ", y, "Sổ cái 621", "621", gap, "Cần: bảng đối chiếu 621 theo nguồn",
                 noi_dung="Số chênh sau khi trừ chứng từ đã liệt kê")
    for r in kq2["bao_hiem"]:
        if (str(r["Họ và tên"]), int(r["Năm"])) in khong_khop:
            continue
        nhom = f"Phụ lục {r['Phụ lục']}: {r['Dấu hiệu']}"
        luong(CHO, nhom, r, "Chưa phải căn cứ loại. Cần: hợp đồng, chấm công, bảng lương, chứng từ chi, cam kết, bảo hiểm")
    for l in nkc:
        if l["tk"].startswith("635") and (l["no"] or (l["co"] and not l["du"].startswith("911"))) and not l["du"].startswith("911"):
            if (l["y"], l["ct"]) in da_dung:
                continue
            them(CHO, "Chi phí tài chính (thuần) TK 635", l["y"], l["ct"], l["tk"], l["no"] or -l["co"],
                 "Cần: hợp đồng vay, góp vốn điều lệ, lãi suất, mục đích vay", ngay=l["gs"], noi_dung=l["dg"])
    ra.sort(key=lambda x: (MUC.index(x["muc"]), x["nhom"], x["y"], str(x["ct"]), x["tk"]))
    return ra, trung


def doanh_thu(h, d):
    kq2, ra = d["kq2"], []
    nguong, ts = h.tc.get("nguong_ung_truoc", 1_000_000_000), h.tc.get("thue_suat_quy_doi", 8)
    for r in kq2["phai_thu"]:
        du = N.loc_so(r.get("Dư Có cuối năm"))
        if r["Năm"] == h.ky[-1] and du >= nguong:
            ra.append((CHO, "Doanh thu có thể chưa ghi nhận", h.ky[-1], round(du / (1 + ts / 100)),
                       f"{r.get('Tên đối tượng')}. Trả trước {du:,.0f}".replace(",", ".") + f", quy về chưa thuế theo giả định {ts}%. Cần: tiến độ, nghiệm thu, bàn giao"))
    for r in kq2["hop_dong"]:
        dt_, gv = N.loc_so(r.get("Doanh thu TK 511")), N.loc_so(r.get("Giá vốn theo hợp đồng"))
        if dt_ and gv and gv >= dt_:
            ra.append((GT, "Hợp đồng bán dưới giá vốn", int(r["Năm"]), round(gv - dt_),
                       f"{r.get('Mã hợp đồng')}. Giá vốn lớn hơn doanh thu. Cần: giá hợp đồng, phụ lục, nghiệm thu"))
    return ra


def o(ws, r, c, v, dam=False, nen=None, so=False, wrap=True, mau="000000", co=10, nghieng=False, giua=False, vien=True, pt=False):
    x = ws.cell(r, c, v)
    x.font = Font(name=F, size=co, bold=dam, color=mau, italic=nghieng)
    x.alignment = Alignment(wrap_text=wrap, vertical="center" if giua else "top", horizontal="center" if giua else None)
    if vien:
        x.border = KHUNG
    if nen:
        x.fill = PatternFill("solid", fgColor=nen)
    if so:
        x.number_format = "#,##0;-#,##0;-"
    if pt:
        x.number_format = "0.00%"
    if hasattr(v, "year"):
        x.number_format = "dd/mm/yyyy"
    return x


def gop(ws, r, text, cuoi, cao=None, **kw):
    o(ws, r, 1, text, vien=False, **kw)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cuoi)
    if cao:
        ws.row_dimensions[r].height = cao


def _moi(wb, ten):
    if ten in wb.sheetnames:
        del wb[ten]
    return wb.create_sheet(ten)


def _dau(ws, r, ten, mau="1F4E78"):
    for c, t in enumerate(ten, 1):
        o(ws, r, c, t, True, mau, mau="FFFFFF", giua=True)


def ghi(wb, h, d, ra, dt_rows):  # d['so_cai'] cần có TK kho
    ky, n = h.ky, len(h.ky)
    CHI_PHI = muc_chi_phi(h.cfg.get("che_do", "TT200"))
    ws = _moi(wb, "Boc_tach_TNDN")
    so_cot_ct = 11 + n + 3
    cuoi = max(1 + 3 * n, 8)
    for i, w in enumerate([34] + [17] * (so_cot_ct - 2) + [52], 1):
        ws.column_dimensions[L(i)].width = w
    gop(ws, 1, "BÓC TÁCH NỘI DUNG CẦN ĐỐI CHIẾU VÀ CHI PHÍ DỰ KIẾN KHÔNG ĐƯỢC TRỪ (nếu công ty không giải trình được)", cuoi, dam=True, co=13, mau="1F4E78")
    gop(ws, 2, f"{h.ten} - MST {h.mst} - kỳ {ky[0]}-{ky[-1]}. Giá trị chưa thuế GTGT. Dự kiến để yêu cầu giải trình, KHÔNG phải số truy thu. Ba mức cộng riêng.", cuoi, 30, nghieng=True)
    if h.thieu:
        gop(ws, 3, "Nguồn còn thiếu, khoản liên quan CHƯA được tính: " + "; ".join(h.thieu), cuoi, 30, dam=True, mau="C00000")
    gop(ws, 4, "A. TỶ LỆ VÀO GIÁ VỐN (theo sổ cái; ô vàng sửa được khi có bảng phân bổ theo hợp đồng)", cuoi, dam=True)
    _dau(ws, 5, ("Chỉ tiêu",) + tuple(str(y) for y in ky))
    s_, w_, g_ = ty_le(d["so_cai"], ky)
    o(ws, 8, 1, "Tỷ lệ xuất bán hàng hóa TK 156 / (tồn đầu + nhập)")
    o(ws, 6, 1, "Tỷ lệ xuất kho TK 152 / (tồn đầu + nhập)")
    o(ws, 7, 1, "Tỷ lệ kết chuyển TK 154 sang giá vốn")
    s, w, g = {}, {}, {}
    for i, y in enumerate(ky):
        for r, nguon_, dich in ((6, s_, s), (7, w_, w), (8, g_, g)):
            tu, mau_so = nguon_[y]
            o(ws, r, 2 + i, f"={tu}/{mau_so}" if mau_so else 0, nen="FFF2CC", pt=True)
            dich[y] = f"Boc_tach_TNDN!${L(2 + i)}${r}"

    dau_ct = 10 + 2 * (len(CHI_PHI) + 5) + 4 + len(dt_rows) + 8
    cuoi_ct = dau_ct + max(len(ra), 1) - 1
    vung = lambda c: f"${L(c)}${dau_ct}:${L(c)}${cuoi_ct}"
    C_GIA, C_CP = 11, 12

    def bang(r, tieu_de, cot_gia):
        gop(ws, r, tieu_de, cuoi, dam=True)
        o(ws, r + 1, 1, "Mục", True, "1F4E78", mau="FFFFFF", giua=True)
        o(ws, r + 2, 1, None, nen="1F4E78")
        for i, m in enumerate(MUC):
            c0 = 2 + i * n
            o(ws, r + 1, c0, m, True, NEN[m], giua=True)
            if n > 1:
                ws.merge_cells(start_row=r + 1, start_column=c0, end_row=r + 1, end_column=c0 + n - 1)
            for j, y in enumerate(ky):
                o(ws, r + 2, c0 + j, f"Năm {y}", True, NEN[m], giua=True)
        d0 = r + 3
        for k, mc in enumerate(CHI_PHI):
            o(ws, d0 + k, 1, mc)
            for i, m in enumerate(MUC):
                for j, y in enumerate(ky):
                    if cot_gia:
                        f = f'=SUMIFS({vung(C_GIA)},{vung(1)},"{m}",{vung(10)},"{mc}",{vung(4)},{y})'
                    else:
                        f = f'=SUMIFS({vung(C_CP + j)},{vung(1)},"{m}",{vung(10)},"{mc}")'
                    o(ws, d0 + k, 2 + i * n + j, f, so=True)
        t = d0 + len(CHI_PHI)
        o(ws, t, 1, "Tổng chi phí", True, "D9E1F2")
        for c in range(2, 2 + 3 * n):
            o(ws, t, c, f"=SUM({L(c)}{d0}:{L(c)}{t-1})", True, "D9E1F2", so=True)
        return t + 2

    r = bang(10, "B. THEO GIÁ TRỊ HÀNG HÓA, DỊCH VỤ CHƯA THUẾ (năm mua, hạch toán)", True)
    r = bang(r, "C. PHẦN ĐÃ VÀO CHI PHÍ: số dự kiến loại (ước tính theo tỷ lệ mục A; năm tính vào chi phí)", False)
    gop(ws, r, "Phần còn dở dang, tồn kho, XDCB, 811, chưa tách được mục không nằm trong bảng C. Sheet này không tính số thuế; xét lỗ, thuế suất, giảm thuế theo skill giam-thue-tndn.", cuoi, 28, nghieng=True)
    r += 2
    gop(ws, r, "D. DOANH THU CẦN XEM (làm tăng thu nhập, không cộng với chi phí; hợp đồng dưới giá vốn là số lỗ)", cuoi, dam=True)
    _dau(ws, r + 1, ("Nhóm", "Mức", "Năm", "Giá trị", "Đối tượng và hồ sơ cần"))
    ws.merge_cells(start_row=r + 1, start_column=5, end_row=r + 1, end_column=cuoi)
    r += 2
    for muc, nhom, y, gia, ghi_ in dt_rows:
        for c, v in enumerate((nhom, muc, y, gia, ghi_), 1):
            o(ws, r, c, v, so=c == 4)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=cuoi)
        ws.row_dimensions[r].height = 28
        r += 1
    assert r + 2 <= dau_ct, (r, dau_ct)
    gop(ws, dau_ct - 2, "E. CHI TIẾT TỪNG CHỨNG TỪ (nguồn cho bảng B, C; lọc theo Mức, Nhóm, Mục)", cuoi, dam=True)
    _dau(ws, dau_ct - 1, ("Mức", "Nhóm cần đối chiếu", "Chứng từ", "Năm", "Số hóa đơn", "MST", "TK ghi Nợ", "Đối tượng", "STT", "Mục", "Giá trị chưa thuế")
         + tuple(f"Vào chi phí {y}" for y in ky) + ("Chưa vào chi phí", "Vì sao cần xem, hồ sơ cần"))
    for i, x in enumerate(ra):
        k = dau_ct + i
        hs = he_so(ky, x["y"], x["kieu"], s, w, g)
        v = [x["muc"], x["nhom"], x["ct"], x["y"], x["hd"], x["mst"], x["tk"], x["ten"], i + 1, x["mc"], x["gt"]]
        v += [f"=ROUND({L(C_GIA)}{k}*{hs[y]},0)" for y in ky]
        v += [f"={L(C_GIA)}{k}-SUM({L(C_CP)}{k}:{L(C_CP + n - 1)}{k})", x["ghi"]]
        for c, val in enumerate(v, 1):
            o(ws, k, c, val, so=c >= C_GIA and c < so_cot_ct, wrap=False, nen=NEN[x["muc"]] if c == 1 else None)
    ws.auto_filter.ref = f"A{dau_ct-1}:{L(so_cot_ct)}{cuoi_ct}"
    ws.freeze_panes = "B4"
    _in(ws)
    _cau_thanh(wb, h, ra, s, w, g)


def _in(ws):
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 8
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _cau_thanh(wb, h, ra, s, w, g):
    ky, n = h.ky, len(h.ky)
    THU_TU = muc_chi_phi(h.cfg.get("che_do", "TT200")) + (XD, B4)
    ws = _moi(wb, "Boc_tach_Cau_thanh")
    rong = [44, 12, 13, 14, 13, 30, 58, 8] + [16] * (2 * n)
    for i, x in enumerate(rong, 1):
        ws.column_dimensions[L(i)].width = x
    cuoi = len(rong)
    cot = [L(9 + i) for i in range(2 * n)]
    dau = ("Ngày", "Chứng từ", "Số hóa đơn", "MST", "Đối tượng, người", "Nội dung, mặt hàng", "TK") + tuple(f"Giá trị {y}" for y in ky) + tuple(f"Vào CP {y}" for y in ky)
    gop(ws, 1, f"CẤU THÀNH TỪNG KHOẢN - {h.ten} - MST {h.mst}", cuoi, dam=True, co=13, mau="1F4E78")
    gop(ws, 2, "Mục chi phí > mức > nhóm > chứng từ. Giá trị chưa thuế. Dự kiến để yêu cầu giải trình, không phải số truy thu.", cuoi, nghieng=True)
    khoa = sorted({(x["mc"], x["muc"], x["nhom"]) for x in ra}, key=lambda k: (THU_TU.index(k[0]), MUC.index(k[1]), k[2]))
    gop(ws, 4, "A. TÓM TẮT", cuoi, dam=True)
    _dau(ws, 5, ("Mục / Nhóm", "Mức") + ("",) * 5 + ("Số dòng",) + dau[7:])
    r, dong_tt, truoc = 6, {}, None
    for k in khoa:
        if k[0] != truoc:
            gop(ws, r, k[0], cuoi, dam=True, nen="D9E1F2")
            truoc, r = k[0], r + 1
        o(ws, r, 1, "   " + k[2])
        o(ws, r, 2, k[1], nen=NEN[k[1]])
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        dong_tt[k] = r
        r += 1
    r += 1
    gop(ws, r, "B. CHI TIẾT", cuoi, dam=True)
    r += 1
    for mc in THU_TU:
        cua = [x for x in ra if x["mc"] == mc]
        if not cua:
            continue
        r += 1
        _dau(ws, r, (mc.upper(),) + dau)
        r += 1
        d_muc = r
        for k in [k for k in khoa if k[0] == mc]:
            ds = [x for x in cua if (x["muc"], x["nhom"]) == k[1:]]
            gop(ws, r, f"{k[1]}: {k[2]} ({len(ds)} dòng). {ds[0]['ghi']}", cuoi, 28, dam=True, nen=NEN[k[1]])
            r += 1
            d0 = r
            for x in ds:
                hs = he_so(ky, x["y"], x["kieu"], s, w, g)
                j = ky.index(x["y"])
                v = ["", x["ngay"], x["ct"], x["hd"], x["mst"], x["ten"], x["noidung"], x["tk"]] + [x["gt"] if y == x["y"] else None for y in ky]
                v += [f"=ROUND({L(9 + j)}{r}*{hs[y]},0)" for y in ky]
                for c, val in enumerate(v, 1):
                    o(ws, r, c, val, so=c >= 9, wrap=False)
                ws.row_dimensions[r].outlineLevel = 1
                r += 1
            o(ws, r, 1, f"Cộng nhóm: {k[2]}", True)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
            t = dong_tt[k]
            o(ws, t, 8, len(ds))
            for i, c in enumerate(cot):
                o(ws, r, 9 + i, f"=SUBTOTAL(9,{c}{d0}:{c}{r-1})", True, so=True)
                o(ws, t, 9 + i, f"={c}{r}", so=True)
            r += 1
        o(ws, r, 1, f"TỔNG {mc.upper()} (cộng ba mức chỉ để đối chiếu)", True, "D9E1F2")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        for i, c in enumerate(cot):
            o(ws, r, 9 + i, f"=SUBTOTAL(9,{c}{d_muc}:{c}{r-1})", True, "D9E1F2", so=True)
        r += 1
    ws.freeze_panes = "A4"
    _in(ws)
