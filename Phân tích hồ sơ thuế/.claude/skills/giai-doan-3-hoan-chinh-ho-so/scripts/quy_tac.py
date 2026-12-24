"""Đánh giá 80 quy tắc cho MỘT hồ sơ. Thiếu nguồn: KHÔNG_ĐỦ_DỮ_LIỆU; chưa viết phép kiểm: CHƯA_TRIỂN_KHAI; không điền 0 giả.

Mã chỉ tiêu BCTC theo B01a-DNN, B02-DNN (Thông tư 133). Chế độ khác thì dừng để bổ sung ánh xạ.
Mọi số đọc từ hồ sơ; không có số viết sẵn.
"""
import collections
import datetime as dt
import math

from kq2_chung import N, so, tag, tv
from kq21 import la_bat_thuong, ngay_doi, trang_thai
from kq22 import cach_ghep, khoa_hoa_don
import sao_ke
import ton_kho_lau

RUN, NODATA, HOLD, NOIMPL, NA_ = "ĐÃ_CHẠY", "KHÔNG_ĐỦ_DỮ_LIỆU", "TREO", "CHƯA_TRIỂN_KHAI", "KHÔNG_ÁP_DỤNG"


def quy_co_bang_ke(bk, chieu):
    """Quý có bảng kê để so với tờ khai. Quý không có dòng nào, hoặc năm chỉ có dòng lạc ở một quý, là thiếu nguồn, không phải bằng 0."""
    co = {(x["nam"], (x["ngay"].month - 1) // 3 + 1) for x in bk if x["chieu"] == chieu}
    nhieu = {y for y, _ in co if sum(1 for z, _ in co if z == y) >= 2}
    return {(y, q) for y, q in co if y in nhieu}


def _sk_ghi_chu(sk):
    pv = sk["pv"]
    a, b = min(x[0] for x in pv.values()), max(x[1] for x in pv.values())
    kh = sk["khop"]
    return (f"{len(sk['tk'])} tài khoản, sao kê từ {a:%d/%m/%Y} đến {b:%d/%m/%Y}; hóa đơn ngoài kỳ sao kê {len(kh['ngoai'])}, sát cuối kỳ {len(kh['cuoi_ky'])}, "
            f"tháng sao kê chưa đủ {len(kh['thang_thieu'])} (không xét)")


def vn(v):
    return f"{v:,.0f}".replace(",", ".") if isinstance(v, (int, float)) else str(v)


def pc(v):
    return f"{v * 100:.2f}%".replace(".", ",")


def tham_so(bo):
    ra = {}
    for r in bo["05_Tham_so"].iter_rows(values_only=True):
        if r and str(r[0] or "").startswith("P"):
            ra[r[0]] = r[3]  # cột Giá trị
    return ra


def bang_ke_goc(d):
    """Đọc thêm ký hiệu hóa đơn trên sheet phẳng 'Bangke'. Trả (số dòng, số dòng trống ký hiệu) hoặc None nếu bố cục khác."""
    n = trong = 0
    for p in d.h.tep("bang_ke", nhieu=True) or []:
        for t, rows in tv.cac_sheet(p):
            if tv.chuan(t) != "bangke":
                continue
            H = [tv.chuan(x) for x in rows[0]]
            if "số seri" not in H or "ngày" not in H:
                return None
            i, j = H.index("số seri"), H.index("ngày")
            for r in rows[1:]:
                ng = tv.ngay(r[j])
                if ng and ng.year in d.ky:
                    n += 1
                    trong += not tv.chu(r[i])
    return (n, trong) if n else None


# Thông tư 200 (B01-DN, B02-DN) sang mã Thông tư 133 mà các phép kiểm dùng: {mã 133: các mã 200 cộng lại}
TT200_CDKT = {"150": ("220",), "170": ("242",), "181": ("152",), "136": ("137",), "142": ("149",), "316": ("320", "338")}
TT200_KQKD = {"24": ("25", "26")}


def doi_tt200(cdkt, kqkd):
    """Đổi CĐKT, KQKD Thông tư 200 sang mã Thông tư 133. Mã không có trong bảng giữ nguyên (cùng nghĩa ở hai mẫu)."""
    b, l_ = dict(cdkt), dict(kqkd)
    for dich, nguon in TT200_CDKT.items():
        b[dich] = sum(cdkt.get(m) or 0 for m in nguon)
    for dich, nguon in TT200_KQKD.items():
        l_[dich] = sum(kqkd.get(m) or 0 for m in nguon)
    return b, l_


def gv_theo_ky(cts):
    """{năm: số chứng từ chỉ có 632} của năm giá vốn kết chuyển theo kỳ (tháng, quý), không theo từng chứng từ bán.
    Nhận biết: chứng từ chỉ có 632 không quá 13 trong năm, còn chứng từ chỉ có 511 chiếm quá nửa chứng từ doanh thu."""
    ra = {}
    for y in {s["y"] for s in cts}:
        ds = [s for s in cts if s["y"] == y]
        chi_gv = [s for s in ds if round(s["gv"]) and not round(s["dt"])]
        co_dt = [s for s in ds if round(s["dt"])]
        chi_dt = [s for s in co_dt if not round(s["gv"])]
        if chi_gv and len(chi_gv) <= 13 and len(chi_dt) * 2 > len(co_dt):
            ra[y] = len(chi_gv)
    return ra


def thu_thap(d, ps):
    che_do = d.h.cfg.get("che_do")
    if che_do not in ("TT133", "TT200"):
        raise SystemExit(f"quy_tac.py chưa ánh xạ chỉ tiêu BCTC theo chế độ {che_do!r} (có TT133, TT200)")
    o = dict(P=ps, tk=d.to_khai_gtgt, inv=d.hddt, bk=d.bang_ke)
    o["thieu_bctc"] = [y for y in d.ky if y not in d.bctc]
    if o["thieu_bctc"]:
        d.ghi_chu.append("Thiếu BCTC năm " + ", ".join(map(str, o["thieu_bctc"])) + ": quy tắc BCTC chỉ xét năm có BCTC, không điền 0")
    bc = {y: doi_tt200(*d.bctc[y]) if che_do == "TT200" else d.bctc[y] for y in d.ky if y in d.bctc}
    o["B"] = {y: collections.defaultdict(float, bc[y][0]) for y in bc}
    o["L"] = {y: collections.defaultdict(float, bc[y][1]) for y in bc}
    q_ = lambda x: (x["nam"], (x["ngay"].month - 1) // 3 + 1)
    o["phu"] = {}
    for chieu in ("MUA", "BAN"):
        co = collections.Counter(q_(x) for x in d.hddt if x["chieu"] == chieu)
        # đếm số hóa đơn, không đếm số dòng: bảng kê có thể ghi mỗi mặt hàng một dòng
        bk_q = collections.Counter((k[0], k[1]) for k in {q_(x) + (x["so"], x["mst"], x["ngay"]) for x in d.bang_ke if x["chieu"] == chieu})
        # quý được coi là có HĐĐT khi số hóa đơn từ một nửa số hóa đơn trên bảng kê (tránh quý mới chuyển đổi, chỉ lác đác vài hóa đơn)
        # và quý phải bắt đầu sau khi công ty đã dùng HĐĐT bán ra (cho lệch 15 ngày đầu năm)
        bat_dau = min((x["ngay"] for x in d.hddt if x["chieu"] == "BAN"), default=dt.date.max)
        dau_quy = lambda k: dt.date(k[0], 3 * k[1] - 2, 1)
        o["phu"][chieu] = {k for k in co if co[k] * 2 >= bk_q.get(k, 0) and (bat_dau - dau_quy(k)).days <= 15}
        o["ghep_" + chieu] = tv.ghep_hoa_don([dict(x) for x in d.hddt if x["chieu"] == chieu and q_(x) in o["phu"][chieu]],
                                             [dict(x) for x in d.bang_ke if x["chieu"] == chieu and q_(x) in o["phu"][chieu]])
    # người bán
    g = {}
    for x in d.co_so("MUA"):
        if x["chieu"] == "MUA":
            s = g.setdefault(x["mst"] or x["ten"], dict(mst=x["mst_hien"], khoa=x["mst"], ten=x["ten"], gt=0.0, thue=0.0, ds=[]))
            s["gt"] += x["gt"]
            s["thue"] += x["thue"]
            s["ds"].append(x)
    ncc = sorted(g.values(), key=lambda s: -s["gt"])
    f0, db = d.f0, d.danh_ba
    for s in ncc:
        s["cv"] = f0.get(s["khoa"]) if f0 is not None else None
        s["tt"] = trang_thai(db.get(s["khoa"])) if db is not None else "Chưa tra"
        s["ngay_doi"] = ngay_doi(db.get(s["khoa"])) if db is not None else None
        s["sau"] = [x for x in s["ds"] if s["ngay_doi"] and x["ngay"] >= s["ngay_doi"]]
    o["ncc"], o["tong_mua"] = ncc, sum(s["gt"] for s in ncc)
    o["f0_tra"], o["db_tra"] = f0 is not None, db is not None
    o["mua_f0"] = [s for s in ncc if s["cv"]]
    o["ban_f0"] = sorted({x["mst"] for x in d.hddt if x["chieu"] == "BAN" and f0 and x["mst"] in f0})
    o["mua_f0_bk"] = []  # hóa đơn chỉ có trên bảng kê đã nằm trong d.co_so("MUA")
    # chứng từ doanh thu - giá vốn
    ct = {}
    dong = [l for l in d.nkc if l["tk"].startswith(("511", "632")) and not l["du"].startswith("911")]
    la_gop = lambda l: (l["tk"].startswith("632") and l["du"].startswith("155") and "giá vốn" in (l["dg"] or "").lower() and "đơn" not in (l["dg"] or "").lower())
    o["gop"] = collections.defaultdict(float)
    for l in dong:
        if la_gop(l):
            o["gop"][l["y"]] += l["no"] - l["co"]
    dong = [l for l in dong if not la_gop(l)]
    o["theo_hd"], theo_ten, khoa, ngay_ban = cach_ghep(dong)
    for l in dong:
            so_ct = khoa(l)
            ng = ngay_ban.get((l["y"], so_ct), l["gs"])
            s = ct.setdefault((l["y"], ng, so_ct), dict(y=l["y"], ngay=ng, ct=so_ct, dt=0.0, gv=0.0, mh=[], so_phieu=[]))
            if l["ct"] not in s["so_phieu"]:
                s["so_phieu"].append(l["ct"])
            if l["tk"].startswith("511"):
                s["dt"] += l["co"] - l["no"]
            else:
                s["gv"] += l["no"] - l["co"]
            ten = (l["dg"] or "").split(" - ", 1)[-1].strip()
            if ten and ten not in s["mh"]:
                s["mh"].append(ten)
    o["ct"] = list(ct.values())
    for s in o["ct"]:
        if s["ct"].startswith("~"):
            s["ct"], s["theo_ten"] = ", ".join(sorted(s["so_phieu"]))[:60], True
    o["gop_thang"] = gv_theo_ky(o["ct"])
    o["lo"] =sorted((s for s in o["ct"] if round(s["dt"]) and round(s["gv"]) and s["dt"] <= s["gv"]), key=lambda s: s["dt"] - s["gv"])
    # doanh thu ghi trước ngày hóa đơn
    hd = collections.defaultdict(list)
    for x in d.hddt:
        if x["chieu"] == "BAN":
            hd[(x["nam"], x["so"])].append(x)
    som = []
    for s in o["ct"]:
        if (s.get("theo_ten") and len(s["so_phieu"]) > 1) or not round(s["dt"]) or (s["y"], (s["ngay"].month - 1) // 3 + 1) not in o["phu"]["BAN"]:
            continue
        ds = hd.get((s["y"], tv.so_hd(s["ct"])), [])
        if any(x["ngay"] == s["ngay"] for x in ds):
            continue
        x = next((x for x in ds if abs(x["gt"] - s["dt"]) <= 1000), None)
        if x and x["ngay"] > s["ngay"]:
            som.append((s, x))
    o["som"] = sorted(som, key=lambda p: p[0]["ngay"])
    # tiền mặt
    o["chi_lon"] = sorted(N.chi_tien_mat(d.nkc, d.h.tc), key=lambda p: p["ngay"])
    gop = collections.defaultdict(list)
    for x in d.bang_ke:
        if x["chieu"] == "MUA" and x["mst"]:
            gop[(x["ngay"], x["mst"])].append(x)
    hoa_don = [dict(x) for ds in gop.values() for x in tv.gop_theo_hoa_don([dict(v) for v in ds])]
    o["cum"] = N.cum_cung_ngay(hoa_don, d.h.tc)
    try:
        o["sk"] = sao_ke.phan_tich(d, hoa_don, d.nkc, d.h.tc, d.h.cfg.get("ten", ""))
    except (ValueError, N.SaiHoSo) as e:
        o["sk"] = None
        d.ghi_chu.append(f"Không phân tích được sao kê ngân hàng: {e}")
    o["ten_mst"] = {x["mst"]: (x["mst_hien"], x["ten"]) for x in d.bang_ke}
    try:
        o["ton"] = ton_kho_lau.phan_tich(d.h)
    except (ValueError, N.SaiHoSo) as e:
        o["ton"] = None
        d.ghi_chu.append(f"Không phân tích được nhập xuất tồn theo mặt hàng: {e}")
    o["cn"] = {(t, y): d.cong_no(t, y) for t in ("131", "331") for y in d.ky}
    o["quy_111"] = {y: sum(l["no"] - l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("111")) for y in d.ky}
    return o


def benford(ds):
    so_dau = [int(str(int(abs(v)))[0]) for v in ds if abs(v) >= 1]
    n = len(so_dau)
    if not n:
        return 0, 0.0
    c = collections.Counter(so_dau)
    return n, sum(abs(c[k] / n - math.log10(1 + 1 / k)) for k in range(1, 10)) / 9


def danh_gia(d, o):
    R, P = {}, o["P"]
    tk, inv, bk, B, L = o["tk"], o["inv"], o["bk"], o["B"], o["L"]
    ys = d.ky
    yb = [y for y in ys if y in B]  # năm có BCTC CQT; năm thiếu không điền 0 (Q1)
    yn = [y for y in ys if y in d.nam_nkc]  # năm có sổ nhật ký chung: phép kiểm dựa trên sổ chỉ xét các năm này
    ghi_yn = "" if yn == ys else (f"Chỉ xét năm có sổ nhật ký chung: {', '.join(map(str, yn))}" if yn else "")
    cuoi, dau = ys[-1], ys[0]
    # quý tờ khai thiếu tháng (khai theo tháng, thiếu tệp) không so: số tờ khai chưa đủ quý sẽ ra lệch giả
    Q_thieu = [(y, q) for y in ys for q in range(1, 5) if (y, q) in tk and tk[(y, q)].get("thang_thieu")]
    Q = [(y, q) for y in ys for q in range(1, 5) if (y, q) in tk and (y, q) not in Q_thieu]
    ghi_q = ("Không so quý tờ khai thiếu tháng: " + "; ".join(f"Q{q}/{y} thiếu tháng {tk[(y, q)]['thang_thieu']}" for y, q in Q_thieu)) if Q_thieu else ""
    tm = d.h.cfg.get("tk_kho") == "156"

    def add(code, status, found=None, **kw):
        assert code not in R, code
        if ghi_q and status == RUN and code in ("GT01", "GT02", "GT03", "GT04", "GT05", "GT10", "TN01"):
            kw["note"] = "; ".join(x for x in (kw.get("note"), ghi_q) if x)
        R[code] = dict(status=status, result=("Có phát hiện" if found else "Không phát hiện") if status == RUN else
                       ("Không áp dụng" if status == NA_ else "Chưa kết luận"), **kw)

    def theo_nam(fn):
        return "; ".join(f"{y}: {fn(y)}" for y in ys)

    def qsum(ds, chieu, y, q, k):
        return sum(x[k] for x in ds if x["chieu"] == chieu and x["nam"] == y and (x["ngay"].month - 1) // 3 + 1 == q)

    co_bk = {c: quy_co_bang_ke(bk, c) for c in ("BAN", "MUA")}

    def lech_q(ds, chieu, ct, k, tol):
        pham_vi = [x for x in Q if x in (o["phu"][chieu] if ds is inv else co_bk[chieu])]
        ra = [(y, q, qsum(ds, chieu, y, q, k) - so(tk[(y, q)].get(ct))) for y, q in pham_vi]
        return [x for x in ra if abs(x[2]) > tol]

    def chu_q(lst):
        return "; ".join(f"Q{q}/{y}: {vn(v)}" for y, q, v in lst) or "không chênh"

    def tl(a, b):
        return a / b if b else 0.0

    S2 = "KQ2.1, sheet KQ2_Doi_chieu_GTGT"
    p01, p02 = P["P01"], P["P02"]

    # ---- chất lượng dữ liệu
    add("DQ01", RUN, True, level="Thông tin", label="Chắc", A="Nguồn còn thiếu", Av=", ".join(x for x in (None if o.get("sk") else "Sao kê ngân hàng", "sổ chi tiết mua hàng", "tờ khai TNCN quý", "bảng lương", "IN06", "IN12") if x), src="KQ1.3, sheet KQ1_Kiem_ke")
    add("DQ02", RUN, False, A="Dòng tổng cộng lẫn trong bảng kê", Av=0, src="Bảng kê: đã loại dòng cộng và khớp dòng tổng của chính tệp")
    sai = [x for x in bk if len(x["mst"]) not in (10, 13)]
    add("DQ03", RUN, bool(sai), label="Chắc", A="Dòng bảng kê MST trống hoặc không đủ 10, 13 số", Av=len(sai), V=sum(abs(x["gt"]) for x in sai),
        src="Bảng kê mua vào, bán ra; KQ tổng hợp 3 giai đoạn", docs="Bảng kê gốc, MST người mua", q="Bổ sung MST người mua cho các dòng bảng kê bán ra để trống.")
    kh = bang_ke_goc(d)
    if kh:
        add("DQ04", RUN, kh[1] > 0, label="Chắc", A="Dòng bảng kê không có số seri", Av=kh[1], B="Tổng dòng", Bv=kh[0], src="Bảng kê, sheet Bangke, cột Số seri")
    else:
        add("DQ04", NOIMPL, missing="Chưa đọc được ký hiệu hóa đơn trên bố cục bảng kê này")
    trung = collections.Counter((x["chieu"], x["so"], x["mst"], x["ngay"], round(x["gt"])) for x in bk)
    # nhiều dòng hàng giống nhau trên một hóa đơn: tổng các dòng bảng kê bằng hóa đơn điện tử thì không phải ghi trùng
    khoa_hd = lambda chieu, mst, so, ngay: (chieu, mst if chieu == "MUA" else None, so, ngay)
    tong_bk, tong_hd = collections.defaultdict(float), collections.defaultdict(float)
    for x in bk:
        tong_bk[khoa_hd(x["chieu"], x["mst"], x["so"], x["ngay"])] += x["gt"]
    for x in d.hddt:
        tong_hd[khoa_hd(x["chieu"], x["mst"], x["so"], x["ngay"])] += x["gt"]
    khop = {k for k, v in tong_bk.items() if k in tong_hd and abs(tong_hd[k] - v) <= 1000}
    nh = [k for k, v in trung.items() if v > 1 and khoa_hd(k[0], k[2], k[1], k[3]) not in khop]
    add("DQ05", RUN, bool(nh), label="Sơ bộ", A="Nhóm dòng bảng kê trùng chiều, số HĐ, MST, ngày, giá trị", Av=len(nh), V=sum(abs(k[4]) * (trung[k] - 1) for k in nh),
        src="Bảng kê, HĐĐT", docs="Hóa đơn gốc", note="Đã loại hóa đơn có tổng các dòng bảng kê khớp hóa đơn điện tử; phần còn lại cần xem hóa đơn")
    add("DQ06", NODATA, missing="Bảng kê không ghi kỳ kê khai của từng hóa đơn")
    tho = TH_loai(d)
    ex = [x for x in bk if (x["so"], x["mst"], x["ngay"]) in tho]
    # với từng dòng: sổ có ghi thuế 133 không, và người bán đó có hóa đơn khác cùng tiền cũng nằm trên bảng kê không
    ghi_chu_ex = []
    for x in ex:
        thue133 = any(l["gs"] == x["ngay"] and tv.so_hd(l["ct"]) == x["so"] and l["tk"].startswith("133") and abs(l["no"] - x["thue"]) <= 1 for l in d.nkc)
        kep = [y for y in bk if y is not x and y["chieu"] == x["chieu"] and y["mst"] == x["mst"] and y["so"] != x["so"] and abs(y["gt"] - x["gt"]) <= 1000]
        ghi_chu_ex.append(f"HĐ {x['so']} ngày {x['ngay']:%d/%m/%Y} MST {x['mst_hien']}: giá trị {vn(x['gt'])}, thuế {vn(x['thue'])}"
                          + (", không có sổ năm này để đối chiếu" if x["ngay"].year not in yn else
                             ", sổ có ghi Nợ 133" if thue133 else ", chưa thấy bút toán 133 cùng số, ngày")
                          + ("; bảng kê còn có HĐ " + ", ".join(f"{y['so']} ngày {y['ngay']:%d/%m/%Y}" for y in kep) + " cùng người bán, cùng tiền: nghi kê khai hai lần" if kep else ""))
    add("DQ07", RUN, bool(ex), label="Chắc", A="Dòng bảng kê trỏ tới hóa đơn đã hủy hoặc đã bị thay thế", Av=len(ex), B="Thuế GTGT của các dòng này", Bv=sum(x["thue"] for x in ex),
        V=sum(abs(x["gt"]) for x in ex), tax="GTGT, TNDN", note=" | ".join(ghi_chu_ex) or None, src="HĐĐT cột tình trạng; bảng kê; nhật ký chung",
        docs="Hóa đơn gốc, hóa đơn thay thế, biên bản hủy, phiếu nhập kho, chứng từ thanh toán",
        q="Giải trình hóa đơn đã hủy, đã bị thay thế vẫn được kê khai khấu trừ và ghi sổ, trong khi có hóa đơn khác cùng người bán, cùng tiền.")
    add("DQ08", NOIMPL, missing="Chưa so số dòng bản bổ sung với bản trước")

    # ---- GTGT
    for code, chieu, ds, ct, k, tol, ten in (("GT01", "BAN", inv, "ct34", "gt", p02, "Doanh thu HĐĐT trừ [34]"), ("GT02", "BAN", bk, "ct34", "gt", p02, "Doanh thu bảng kê trừ [34]")):
        h = lech_q(ds, chieu, ct, k, tol)
        phu = o["phu"][chieu] if ds is inv else co_bk[chieu]
        nguon = "hóa đơn điện tử" if ds is inv else "bảng kê"
        if not set(Q) & set(phu):
            add(code, NODATA, missing=f"Không quý nào có {nguon} bán ra để so", tax="GTGT")
            continue
        add(code, RUN, bool(h), label="Sơ bộ", A=ten, Av=chu_q(h), thr=f"P02 = {vn(p02)}", tax="GTGT", V=sum(abs(v) for *_, v in h), src=S2, docs="Tờ khai, hóa đơn bán ra",
            note=None if len(set(Q) & set(phu)) == len(Q) else f"Chỉ so {len(set(Q) & set(phu))}/{len(Q)} quý có {nguon}")
    h, b_ = lech_q(inv, "BAN", "ct35", "thue", p01), lech_q(bk, "BAN", "ct35", "thue", p01)
    add("GT03", RUN, bool(h or b_), label="Sơ bộ", A="Thuế HĐĐT trừ [35]", Av=chu_q(h), B="Thuế bảng kê trừ [35]", Bv=chu_q(b_), tax="GTGT",
        V=sum(abs(v) for *_, v in h), src=S2, docs="Hóa đơn bán ra theo quý")
    for code, ct, k, tol, ten in (("GT04", "ct23", "gt", p02, "[23]"), ("GT05", "ct24", "thue", p01, "[24]")):
        h, b_ = lech_q(inv, "MUA", ct, k, tol), lech_q(bk, "MUA", ct, k, tol)
        add(code, RUN, bool(h or b_), label="Sơ bộ", A=f"HĐĐT mua vào trừ {ten}", Av=chu_q(h), B=f"Bảng kê trừ {ten}", Bv=chu_q(b_), tax="GTGT",
            V=sum(abs(v) for *_, v in h), src=S2, docs="Bảng kê, HĐĐT mua vào, tờ khai bổ sung", note="Số tiền là tổng trị tuyệt đối chênh theo quý, không phải số thuế truy thu",
            q=f"Giải trình chênh lệch giữa HĐĐT mua vào, bảng kê và chỉ tiêu {ten} các quý.")
    thang = []
    for y in yn:
        for m in range(1, 13):
            a = sum(x["thue"] for x in bk if x["chieu"] == "MUA" and x["ngay"].year == y and x["ngay"].month == m)
            c = sum(l["no"] for l in d.nkc if l["y"] == y and l["gs"].month == m and l["tk"].startswith("133"))
            if abs(a - c) > p01:
                thang.append((y, m, a - c))
    quy_lech = sum(1 for y, q in Q if y in yn and abs(sum(x["thue"] for x in bk if x["chieu"] == "MUA" and x["nam"] == y and (x["ngay"].month - 1) // 3 + 1 == q)
                                          - sum(l["no"] for l in d.nkc if l["y"] == y and (l["gs"].month - 1) // 3 + 1 == q and l["tk"].startswith("133"))) > p01)
    if yn:
        add("GT06", RUN, bool(thang), label="Sơ bộ", A="Số tháng thuế bảng kê khác phát sinh Nợ 133", Av=len(thang), tax="GTGT", V=sum(abs(v) for *_, v in thang),
            M="; ".join(f"T{m}/{y}: {vn(v)}" for y, m, v in thang)[:600], src="Bảng kê; nhật ký chung TK 133", docs="Sổ cái 133 theo tháng",
            note=f"Cộng theo quý: {quy_lech} quý lệch. Lệch tháng có thể do hạch toán khác tháng" + (f". {ghi_yn}" if ghi_yn else ""))
    else:
        add("GT06", NODATA, missing="Sổ nhật ký chung hoặc sổ cái TK 133", tax="GTGT")
    g = o["ghep_MUA"]
    for code, ds, ten, doc_, cau in (("GT07", g["chi_bang_ke"], "Hóa đơn mua chỉ có trên bảng kê", "Hóa đơn gốc, tra cứu HĐĐT, chứng từ thanh toán",
                                      "Xuất trình hóa đơn mua có trên bảng kê nhưng không thấy trên HĐĐT."),
                                     ("GT08", g["chi_hddt"], "Hóa đơn mua trên HĐĐT không có trên bảng kê", "Sổ theo dõi hóa đơn chưa kê khai, chứng từ ghi chi phí",
                                      "Giải trình hóa đơn mua không kê khai khấu trừ: lý do, có ghi vào chi phí hay không.")):
        add(code, RUN, bool(ds), label="Sơ bộ", A=ten, Av=len(ds), V=sum(abs(x["gt"]) for x in ds), tax="GTGT", src="KQ2.1; tổng hợp 3 giai đoạn, sheet chênh lệch", docs=doc_, q=cau,
            note="Ghép theo số và MST, rồi ngày và tiền")
    lt = g["lech_tien"]
    add("GT09", RUN, bool(lt), label="Sơ bộ", A="Hóa đơn cùng số, cùng MST lệch tiền", Av=len(lt), tax="GTGT", V=sum(abs(a["gt"] - b["gt"]) for a, b in lt),
        src="HĐĐT, bảng kê", docs="Hóa đơn gốc, hóa đơn điều chỉnh")
    la = [(y, q, so(tk[(y, q)]["ct35"]) / so(tk[(y, q)]["ct34"])) for y, q in Q if so(tk[(y, q)]["ct34"])]
    la = [(y, q, r) for y, q, r in la if abs(r - 0.08) > 0.0005 and abs(r - 0.10) > 0.0005]
    add("GT10", RUN, bool(la), label="Sơ bộ", A="Thuế suất bình quân [35]/[34] ngoài 8% và 10%", Av="; ".join(f"Q{q}/{y}: {pc(r)}" for y, q, r in la) or "không có",
        tax="GTGT", src="Tờ khai GTGT", docs="Hóa đơn bán ra theo thuế suất", note="Có thể do một quý có cả hàng 8% và 10%")
    c43 = {y: so(tk[(y, 4)]["ct43"]) for y in yb if (y, 4) in tk}
    ch = {y: B[y]["181"] - c43.get(y, 0) for y in yb}
    add("GT11", RUN, any(abs(v) > p01 for v in ch.values()), label="Sơ bộ", A="BCTC [181] thuế GTGT được khấu trừ", Av="; ".join(f"{y}: {vn(B[y]['181'])}" for y in yb), B="[43] quý 4",
        Bv="; ".join(f"{y}: {vn(c43.get(y, 0))}" for y in yb), M="; ".join(f"{y}: chênh {vn(ch[y])}" for y in yb), tax="GTGT", V=sum(abs(v) for v in ch.values() if abs(v) > p01),
        src="BCTC; tờ khai GTGT quý 4", docs="Sổ cái 133, bảng đối chiếu", q="Giải trình chênh giữa thuế GTGT được khấu trừ trên BCTC và chỉ tiêu [43] quý 4.",
        note=("Thiếu BCTC " + ", ".join(map(str, o["thieu_bctc"])) if o.get("thieu_bctc") else None))
    gh = {y: P["P09"] * (B[y]["140"] + B[y]["150"]) for y in yb}
    add("GT12", RUN, any(c43.get(y, 0) > gh[y] for y in yb), A="[43] quý 4", Av="; ".join(f"{y}: {vn(c43.get(y, 0))}" for y in yb), B="10% x (HTK + TSCĐ)", Bv="; ".join(f"{y}: {vn(gh[y])}" for y in yb),
        tax="GTGT", src="BCTC [140], [150]; tờ khai")
    kct = sum(so(tk[k]["ct26"]) for k in Q)
    add("GT13", RUN, kct > 0, A="[26] doanh thu không chịu thuế", Av=kct, tax="GTGT", src="Tờ khai GTGT")
    bs = [(y, q) for y, q in Q if tk[(y, q)].get("loaiTKhai") == "B" or so(tk[(y, q)].get("ct37")) or so(tk[(y, q)].get("ct38"))]
    add("GT14", RUN, bool(bs), level="Thông tin", label="Chắc", A="Quý có tờ khai bổ sung hoặc điều chỉnh [37], [38]", Av=", ".join(f"Q{q}/{y}" for y, q in bs) or "không có",
        tax="GTGT", V=sum(so(tk[k].get("ct37")) + so(tk[k].get("ct38")) for k in bs), src="Tờ khai GTGT")
    lien = 0
    for k in Q:
        lien = lien + 1 if so(tk[k]["ct43"]) > 0 else 0
    add("GT15", RUN, lien >= P["P22"] or any(so(tk[k]["ct42"]) > 0 for k in Q), label="Chắc", A="Số quý liên tiếp còn khấu trừ", Av=lien, thr=f"P22 = {P['P22']}",
        tax="GTGT", V=c43.get(cuoi, c43.get(yb[-1] if yb else None)), src="Tờ khai GTGT [43]", docs="Sổ 133, tồn kho", q="Giải trình thuế đầu vào còn được khấu trừ kéo dài.")
    sk = o.get("sk")
    if sk is None:
        add("GT16", HOLD, missing="Chưa có sao kê ngân hàng, ủy nhiệm chi")
    else:
        kh = sk["khop"]
        chua = kh["doi_tuong"] + kh["khong_thay"]
        add("GT16", RUN, bool(chua), label="Sơ bộ", A="Hóa đơn mua đạt ngưỡng không có giao dịch chi ngân hàng cùng số tiền",
            Av=f"{len(chua)} / {kh['tong']}", B="Đã khớp số tiền", Bv=len(kh["khop"]), tax="GTGT", V=sum(x.get("thue", 0) for x in chua),
            src="Sao kê ngân hàng; bảng kê mua vào", docs="Ủy nhiệm chi, giấy báo nợ, hợp đồng, biên bản bù trừ công nợ",
            q="Cung cấp chứng từ thanh toán không dùng tiền mặt của các hóa đơn đạt ngưỡng chưa thấy trên sao kê.",
            note=_sk_ghi_chu(sk) + "; số tiền là thuế GTGT đầu vào của các hóa đơn chưa khớp. Chưa phải căn cứ loại thuế: có thể trả bằng tài khoản khác, bù trừ công nợ hoặc tiền mặt.")

    # ---- TNDN, BCTC (chỉ năm có BCTC; năm thiếu không điền 0)
    dt01 = {y: L[y]["01"] for y in yb}
    dt10 = {y: L[y]["10"] for y in yb}
    gvr = {y: tl(L[y]["11"], dt10[y]) for y in yb}
    du_q = [y for y in yb if all((y, q) in Q for q in range(1, 5))]  # năm có BCTC và đủ 4 quý tờ khai
    t1 = {y: dt01[y] - sum(so(tk[(y, q)]["ct34"]) for q in range(1, 5)) for y in du_q}
    add("TN01", RUN, any(abs(v) > p02 for v in t1.values()), A="BCTC [01] trừ tổng [34]", Av="; ".join(f"{y}: {vn(v)}" for y, v in t1.items()), tax="TNDN", src="BCTC; tờ khai GTGT",
        note=None if du_q == ys else "Không so năm thiếu tờ khai: " + ", ".join(str(y) for y in ys if y not in du_q))
    tndn = {y: d.doanh_thu_tndn(y) for y in ys}
    du_nam = [y for y in ys if tndn[y] is not None and all((y, q) in o["phu"]["BAN"] for q in range(1, 5))]
    if du_nam:
        t2 = {y: tndn[y] - sum(x["gt"] for x in inv if x["chieu"] == "BAN" and x["nam"] == y) for y in du_nam}
        add("TN02", RUN, any(abs(v) > p02 for v in t2.values()), label="Sơ bộ", A="Doanh thu TNDN (PL 03-1A [04]) trừ HĐĐT", Av="; ".join(f"{y}: {vn(v)}" for y, v in t2.items()), tax="TNDN",
            V=sum(abs(v) for v in t2.values()), src="Tờ khai TNDN; HĐĐT")
    else:
        add("TN02", NODATA, missing="Không đọc được phụ lục 03-1A hoặc không có năm đủ hóa đơn điện tử")
    gm = {y: tl(L[y]["20"], dt10[y]) for y in yb}
    add("TN03", RUN, any(v < P["P17"] for v in gm.values()), level="Cao", label="Sơ bộ", A="Biên lãi gộp", Av="; ".join(f"{y}: {pc(gm[y])}" for y in yb), B="Lãi gộp", Bv="; ".join(f"{y}: {vn(L[y]['20'])}" for y in yb),
        thr=f"P17 = {pc(P['P17'])}", tax="TNDN", V=sum(L[y]["20"] for y in yb), src="BCTC [20]/[10]", docs="Bảng tính giá vốn, phiếu xuất kho, bảng giá bán",
        q="Giải trình biên lãi gộp rất thấp cả hai năm.", note="Chưa so tỷ suất ngành" + (f"; thiếu BCTC {', '.join(map(str, o['thieu_bctc']))}" if o.get("thieu_bctc") else ""))
    add("TN04", RUN, any(v > P["P18"] for v in gvr.values()), label="Sơ bộ", A="Giá vốn / doanh thu thuần", Av="; ".join(f"{y}: {pc(gvr[y])}" for y in yb), thr=f"P18 = {pc(P['P18'])}",
        tax="TNDN", V=(L[yb[-1]]["11"] if yb else None), src="BCTC [11]/[10]", docs="Phiếu xuất kho, phương pháp tính giá, hóa đơn mua theo mặt hàng",
        q="Giải trình tỷ lệ giá vốn trên doanh thu gần 100%.", note="Sơ bộ, chưa so ngành")
    r5 = {y: tl(B[y]["140"] + B[y]["170"], dt01[y]) for y in yb}
    add("TN05", RUN, any(v > P["P05"] for v in r5.values()), A="(HTK + XDCB dở dang) / doanh thu", Av="; ".join(f"{y}: {pc(r5[y])}" for y in yb), thr=f"P05 = {pc(P['P05'])}", tax="TNDN", src="BCTC")
    r6 = {y: tl(B[y]["312"], dt01[y]) for y in yb}
    add("TN06", RUN, any(v > P["P06"] for v in r6.values()), label="Sơ bộ", A="Người mua trả trước [312] / doanh thu", Av="; ".join(f"{y}: {pc(r6[y])}" for y in yb), tax="TNDN", src="BCTC")
    if d.h.cfg.get("che_do") == "TT200":  # B01-DN tách riêng: [318], [336] doanh thu chưa thực hiện; [315], [333] chi phí phải trả
        dtc = {y: B[y]["318"] + B[y]["336"] for y in yb}
        cpt = {y: B[y]["315"] + B[y]["333"] for y in yb}
        add("TN07", RUN, any(v > 0 for v in dtc.values()), level="Thấp", A="Doanh thu chưa thực hiện [318] + [336]", Av="; ".join(f"{y}: {vn(dtc[y])}" for y in yb), tax="TNDN", src="BCTC B01-DN")
        add("TN08", RUN, any(v > 0 for v in cpt.values()), level="Thấp", A="Chi phí phải trả [315] + [333]", Av="; ".join(f"{y}: {vn(cpt[y])}" for y in yb), tax="TNDN", src="BCTC B01-DN",
            docs="Sổ chi tiết 335, chứng từ chi phí trích trước")
    else:
        add("TN07", NODATA, missing="B01a-DNN không có chỉ tiêu doanh thu chưa thực hiện riêng", tax="TNDN")
        add("TN08", NODATA, missing="B01a-DNN không tách chi phí phải trả khỏi phải trả khác", tax="TNDN")
    add("TN09", RUN, any(B[y]["170"] > 0 for y in yb), level="Thấp", A="XDCB dở dang [170]", Av="; ".join(f"{y}: {vn(B[y]['170'])}" for y in yb), tax="TNDN", src="BCTC")
    for code in ("TN10", "TN11", "TN13", "TN16"):
        add(code, NOIMPL, missing="Chưa bóc chỉ tiêu từ phụ lục tờ khai, thuyết minh", tax="TNDN")
    add("TN12", RUN, any(B[y]["136"] or B[y]["142"] for y in yb), A="Dự phòng [136], [142]", Av="; ".join(f"{y}: {vn(B[y]['136'] + B[y]['142'])}" for y in yb), tax="TNDN", src="BCTC")
    kh214 = {y: sum(l["co"] - 0 for l in d.nkc if l["y"] == y and l["tk"].startswith("214") and not l["du"].startswith("911")) for y in yn}
    eb = {y: L[y]["50"] + L[y]["23"] + kh214.get(y, 0) for y in yb}
    add("TN14", NODATA, missing="Phụ lục giao dịch liên kết (khống chế lãi vay chỉ áp khi có giao dịch liên kết)", tax="TNDN",
        note="Tham khảo: chi phí tài chính [22] " + "; ".join(f"{y}: {vn(L[y]['22'])}" for y in yb) + "; vay [316] " + "; ".join(f"{y}: {vn(B[y]['316'])}" for y in yb))
    von = {y: B[y]["411"] for y in yb}
    vdl = d.h.cfg.get("von_dieu_le")
    if vdl:
        add("TN15", RUN, any(von[y] < vdl and B[y]["316"] > 0 for y in yb), A="Vốn góp [411]", Av="; ".join(f"{y}: {vn(von[y])}" for y in yb), B="Vốn điều lệ đăng ký", Bv=vdl, tax="TNDN",
            src="BCTC; lịch sử đăng ký thuế", note="Vốn trên sổ bằng vốn điều lệ; chưa kiểm chứng từ góp vốn")
    else:
        add("TN15", NODATA, missing="Vốn điều lệ đăng ký", tax="TNDN")
    r17 = {y: tl(B[y]["311"], dt01[y]) for y in yb}
    add("TN17", RUN, any(v > P.get("P23", 0.1) for v in r17.values()), label="Sơ bộ", A="Phải trả người bán [311] / doanh thu", Av="; ".join(f"{y}: {pc(r17[y])}" for y in yb), tax="TNDN",
        V=(B[yb[-1]]["311"] if yb else None), src="BCTC; KQ2.2", docs="Sổ chi tiết 331, đối chiếu công nợ")
    # lương, bảo hiểm, vay, mượn, nộp thuế, trả lại tiền khách hàng không phải mua hàng
    chi_mua = [p for p in o["chi_lon"] if not any(k.startswith(("131", "341", "112", "111", "334", "338", "333")) for k in p["du"])]
    if yn:
        add("TN18", RUN, bool(chi_mua), label="Sơ bộ", A="Phiếu chi tiền mặt đạt ngưỡng cho mua hàng, dịch vụ, chi phí", Av=len(chi_mua), V=sum(p["tong"] for p in chi_mua), tax="TNDN",
            src="Nhật ký chung TK 111", note="Phiếu chi trả lại khách hàng, lương, bảo hiểm, vay mượn, nộp thuế xét ở TT03; chưa xét chi phí không được trừ khác" + (f". {ghi_yn}" if ghi_yn else ""))
    else:
        add("TN18", NODATA, missing="Sổ nhật ký chung hoặc sổ quỹ tiền mặt", tax="TNDN")
    cit = {y: tl(L[y]["51"], dt10[y]) for y in yb}
    add("TN19", RUN, (any(L[y]["50"] < 0 for y in yb) or (yb and cit[yb[-1]] < cit[yb[0]] - 0.02)), label="Sơ bộ", A="Thuế TNDN [51] / doanh thu thuần", Av="; ".join(f"{y}: {pc(cit[y])}" for y in yb), tax="TNDN",
        src="BCTC", note="Chỉ so giữa hai năm và lỗ; tỷ lệ rất thấp cả hai năm đã nêu ở TN03")
    add("TN20", NODATA, missing="Sổ tài sản cố định, bảng tính khấu hao", tax="TNDN",
        note=f"Khấu hao ghi sổ (Có 214): {'; '.join(f'{y}: {vn(kh214[y])}' for y in yn)}" if yn else None)
    mon = collections.defaultdict(float)
    for x in bk:
        if x["chieu"] == "BAN":
            mon[(x["nam"], x["ngay"].month)] += x["gt"]
    tb = {y: sum(v for (a, _), v in mon.items() if a == y) / 12 for y in ys}
    dinh = [(y, m, mon[(y, m)]) for y in ys for m in (3, 6, 9, 12) if mon[(y, m)] > 2 * tb[y]]
    add("TN21", RUN, bool(dinh), label="Sơ bộ", A="Tháng cuối quý có doanh thu trên 2 lần bình quân", Av="; ".join(f"T{m}/{y}: {vn(v)}" for y, m, v in dinh) or "không có",
        thr="2 lần bình quân (ngưỡng tạm)", tax="TNDN", V=sum(v for *_, v in dinh), src="Bảng kê bán ra", docs="Biên bản giao nhận cuối quý")
    sga = {y: tl(L[y]["24"], dt10[y]) for y in yb}
    add("TN22", RUN, bool(yb) and abs(sga[yb[-1]] - sga[yb[0]]) > 0.02, label="Sơ bộ", A=("Chi phí bán hàng, quản lý doanh nghiệp [25] + [26] / doanh thu" if d.h.cfg.get("che_do") == "TT200" else "Chi phí quản lý kinh doanh [24] / doanh thu"), Av="; ".join(f"{y}: {pc(sga[y])}" for y in yb), thr="Lệch trên 2 điểm (tạm)",
        tax="TNDN", src="BCTC", note="Chi phí rất thấp so doanh thu; không có lương, thuê kho, vận chuyển (xem dấu hiệu ngoài quy tắc)")

    # ---- người bán, người mua
    mf = sum(s["gt"] for s in o["mua_f0"])
    if o["f0_tra"]:
        bk_f0 = o["mua_f0_bk"]
        add("HD01", RUN, bool(o["mua_f0"] or bk_f0), label="Sơ bộ", A="Người bán thuộc sheet F0" + (f" (gồm {len(bk_f0)} người bán chỉ có trên bảng kê)" if bk_f0 else ""),
            Av=f"{len(o['mua_f0']) + len(bk_f0)} / {len(o['ncc']) + len(bk_f0)}", V=mf + sum(s["gt"] for s in bk_f0), tax="GTGT",
            src="KQ2.1, KQ2_NCC_mua_vao; sổ cảnh báo", note="Không thấy trong sổ chưa phải xác nhận an toàn")
        add("HD03", RUN, tl(mf, o["tong_mua"]) > P["P13"], A="Mua từ người bán F0 / tổng mua", Av=pc(tl(mf, o["tong_mua"])), thr=f"P13 = {pc(P['P13'])}", tax="GTGT", src="KQ2.1")
        add("HD08", RUN, bool(o["ban_f0"]), A="Người mua thuộc sheet F0", Av=len(o["ban_f0"]), tax="GTGT", src="HĐĐT bán ra; sổ cảnh báo")
    else:
        for code in ("HD01", "HD03", "HD08"):
            add(code, NODATA, missing="Không có sổ cảnh báo")
    sau = [s for s in o["ncc"] if s["sau"]]
    bt = [s for s in o["ncc"] if la_bat_thuong(s["tt"])]
    if o["db_tra"]:
        add("HD02", RUN, bool(sau), label="Sơ bộ", A="Người bán có hóa đơn lập từ ngày đổi trạng thái", Av=len(sau), B="Người bán trạng thái bất thường", Bv=f"{len(bt)}; mua {vn(sum(s['gt'] for s in bt))}",
            V=sum(x["gt"] for s in sau for x in s["sau"]), tax="GTGT", src="Danh bạ trạng thái; HĐĐT")
    else:
        add("HD02", NODATA, missing="Không có danh bạ trạng thái")
    top = sum(s["gt"] for s in o["ncc"][:5])
    add("HD04", RUN, tl(top, o["tong_mua"]) > P["P14"], label="Chắc", A="5 người bán lớn nhất / tổng mua", Av=pc(tl(top, o["tong_mua"])), thr=f"P14 = {pc(P['P14'])}", tax="GTGT", V=top,
        src="KQ2.1", docs="Hợp đồng, giao nhận, thanh toán với 5 người bán", q="Cung cấp hợp đồng, chứng từ giao nhận và thanh toán của 5 người bán lớn nhất.")
    add("HD05", NOIMPL, missing="Chưa lấy ngày cấp MST của người bán")
    n, mad = benford([x["gt"] for x in inv if x["chieu"] == "MUA"])
    if n >= P["P16"]:
        add("HD06", RUN, mad > P["P15"], label="Sơ bộ", level="Thấp", A="Độ lệch trung bình chữ số đầu (MAD) giá trị hóa đơn mua", Av=round(mad, 4), B="Số hóa đơn", Bv=n,
            thr=f"P15 = {P['P15']}", src="HĐĐT mua vào", note="Chỉ là chỉ báo thống kê")
    else:
        add("HD06", NODATA, missing=f"Dưới {P['P16']} hóa đơn")
    add("HD07", HOLD, missing="Hóa đơn điện tử không có mặt hàng, đơn giá; chưa có giá tham chiếu ngành")
    mua_m = {x["mst"] for x in inv if x["chieu"] == "MUA" and x["mst"]}
    hai = sorted(mua_m & {x["mst"] for x in inv if x["chieu"] == "BAN" and x["mst"]})
    gt2 = sum(x["gt"] for x in inv if x["mst"] in hai)
    add("HD09", RUN, bool(hai), label="Sơ bộ", A="Đối tác vừa bán cho vừa mua của công ty", Av=len(hai), V=gt2, src="HĐĐT mua vào, bán ra", docs="Hợp đồng hai chiều, bù trừ công nợ, giao nhận",
        obj="; ".join(next(x["ten"] for x in inv if x["mst"] == m) for m in hai[:5]), q="Giải trình giao dịch hai chiều với cùng đối tác." if hai else None)

    # ---- tiền
    tong_cum = sum(c["gt"] + c["thue"] for c in o["cum"])
    add("TT01", RUN, bool(o["cum"]), label="Sơ bộ", A="Cụm từ 2 hóa đơn cùng ngày, cùng người bán đạt ngưỡng", Av=len(o["cum"]), V=tong_cum, thr="P10, P11", tax="GTGT",
        src="KQ2.2, mục 3b", docs="Ủy nhiệm chi, giấy báo nợ từng cụm", q="Xuất trình chứng từ thanh toán không dùng tiền mặt cho các cụm hóa đơn cùng ngày.",
        note="Chưa phải vi phạm: chỉ là danh sách phải kiểm chứng từ thanh toán")
    if sk is None:
        add("TT02", HOLD, missing="Chưa có sao kê ngân hàng")
    else:
        kt = sk["khop"]["khong_thay"]
        add("TT02", RUN, bool(kt), label="Sơ bộ", A="Hóa đơn mua đạt ngưỡng, không thấy giao dịch ngân hàng nào khớp (cả số tiền và tên người bán)",
            Av=f"{len(kt)} / {sk['khop']['tong']}", B="Có giao dịch nhắc tên người bán nhưng khác số tiền", Bv=len(sk["khop"]["doi_tuong"]), tax="GTGT",
            V=sum(x["gt"] for x in kt), src="Sao kê ngân hàng; bảng kê mua vào", docs="Ủy nhiệm chi, giấy báo nợ, sổ quỹ tiền mặt, hợp đồng",
            q="Giải trình cách thanh toán các hóa đơn đạt ngưỡng không thấy trên sao kê.", note=_sk_ghi_chu(sk))
    tong_chi = sum(p["tong"] for p in o["chi_lon"])
    if not yn:
        add("TT03", NODATA, missing="Sổ nhật ký chung hoặc sổ quỹ tiền mặt")
    else:
      add("TT03", RUN, bool(o["chi_lon"]), label="Sơ bộ", A="Phiếu chi tiền mặt đạt ngưỡng", Av=len(o["chi_lon"]), V=tong_chi,
        M="; ".join(f"{p['ct']} {p['ngay']:%d/%m/%Y}: {vn(p['tong'])} ({', '.join(p['du'])})" for p in o["chi_lon"])[:600], src="Nhật ký chung TK 111",
        B="Theo tài khoản đối ứng", Bv="; ".join(f"{k}: {vn(v)}" for k, v in sorted(_theo_tk(o["chi_lon"]).items(), key=lambda x: -x[1])[:5]),
        docs="Phiếu chi, chứng từ người nhận, hợp đồng vay, bảng lương, biên bản kiểm quỹ", q="Giải trình các khoản chi tiền mặt giá trị lớn: người nhận, nguồn tiền, chứng từ theo từng khoản.")
    if sk is None:
        add("TT04", NODATA, missing="Chưa có sao kê ngân hàng để theo dòng tiền")
    else:
        hai, hoan = sk["hai_chieu"], sk["hoan"]
        add("TT04", RUN, bool(hai or hoan), label="Sơ bộ", A="Đối tác vừa chuyển tiền vào vừa nhận tiền ra từ 100 triệu mỗi chiều", Av=len(hai),
            B="Khoản chi đúng bằng khoản đã nhận của cùng đối tác trong 45 ngày", Bv=len(hoan), tax="TNDN", src="Sao kê ngân hàng",
            M="; ".join(f"{h['ten'][:30]}: vào {vn(h['vao'])}, ra {vn(h['ra'])}" for h in hai[:4])
            + ("; " if hai and hoan else "") + "; ".join(f"{h['ten'][:20]} {vn(h['so'])} nhận {h['vao']:%d/%m/%Y} trả {h['ra']:%d/%m/%Y}" for h in hoan[:4]),
            docs="Hợp đồng vay, tạm ứng, biên bản hoàn trả, hợp đồng bán hàng với đối tác", q="Giải trình quan hệ tiền vào, ra với đối tác hai chiều và các khoản hoàn trả.",
            note="Chưa phải vi phạm: có thể là vay, tạm ứng, hoàn trả thanh toán thừa. " + _sk_ghi_chu(sk))
    du = {(t, y): (sum(x["so"][4] for x in o["cn"][(t, y)][0]), sum(x["so"][5] for x in o["cn"][(t, y)][0])) for t, y in o["cn"] if o["cn"][(t, y)]}
    am131 = du.get(("131", cuoi), (0, 0))[1]
    am331 = du.get(("331", cuoi), (0, 0))[0]
    if ("131", cuoi) not in du and ("331", cuoi) not in du:
        add("TT05", NODATA, missing=f"Sổ chi tiết công nợ 131, 331 năm {cuoi}")
    else:
      add("TT05", RUN, am131 > 0 or am331 > 0, label="Sơ bộ", A=f"Dư Có TK 131 cuối {cuoi}", Av=am131, B=f"Dư Nợ TK 331 cuối {cuoi}", Bv=am331, V=am131 + am331,
        src="Tổng hợp công nợ; KQ2.2", docs="Đối chiếu công nợ từng đối tượng")
    if sk is None:
        add("TT06", RUN, True, level="Trung bình", label="Chắc", A="Sao kê ngân hàng", Av="Chưa cung cấp", src="KQ1.3", docs="Sao kê tất cả tài khoản, cả kỳ, có xác nhận",
            q="Cung cấp sao kê tất cả tài khoản ngân hàng cả kỳ.")
    else:
        thieu = ", ".join(map(str, sk["thieu_nam"]))
        add("TT06", RUN, bool(sk["lech"] or sk["chuyen"] or sk["thieu_nam"]), level="Trung bình", label="Sơ bộ", A="Sao kê ngân hàng đã cung cấp", Av=_sk_ghi_chu(sk),
            B="Tháng sổ TK 112 lệch sao kê trên 1 triệu đồng", Bv=("; ".join(f"T{x['m']}/{x['y']}: thu {vn(x['lech_thu'])}, chi {vn(x['lech_chi'])}" for x in sk["lech"][:8]) or "không có"),
            M=(f"Giao dịch chuyển sang tài khoản khác: {len(sk['chuyen'])}" if sk["chuyen"] else None), src="Sao kê ngân hàng; nhật ký chung TK 112",
            docs="Sao kê tất cả tài khoản, cả kỳ, có xác nhận; danh sách tài khoản đã khai",
            q="Cung cấp sao kê các tài khoản còn thiếu và giải trình các tháng sổ không khớp sao kê." + (f" Chưa có sao kê năm {thieu}." if thieu else ""),
            note="Lệch giữa sổ và sao kê có thể do sao kê thiếu giao dịch hoặc còn tài khoản khác; cần xác minh với công ty")

    # ---- kho
    if o["ton"] is None:
        for code in ("KH01", "KH02", "KH06", "KH07"):
            add(code, NODATA, missing="Báo cáo nhập xuất tồn theo mặt hàng đủ các năm", tax="TNDN")
        if tm:
            for code in ("KH03", "KH05"):
                add(code, NA_, missing="Doanh nghiệp thương mại, không tính giá thành")
        else:
            add("KH03", NODATA, missing="Định mức tiêu hao, sản lượng")
            add("KH05", NODATA, missing="Bảng tính giá thành đơn vị, sản lượng")
        so_sanh = {}
        for y in ys:
            s = d.so_tk[y]
            du_ = [s[t]["ck"][0] - s[t]["ck"][1] for t in ("152", "154", "155") if t in s] + ([s["156"]["ck"][0] - s["156"]["ck"][1]] if "156" in s else [])
            if y in B and all(t in s for t in ("152", "154", "155")):  # chỉ so năm đủ sổ các tài khoản kho và có BCTC
                so_sanh[y] = sum(du_) - B[y]["140"]
        if so_sanh:
            add("KH04", RUN, any(abs(v) > 1000 for v in so_sanh.values()), label="Sơ bộ", A="Tồn kho sổ (152 + 154 + 155 + 156) trừ BCTC [140]",
                Av="; ".join(f"{y}: {vn(v)}" for y, v in so_sanh.items()), V=sum(abs(v) for v in so_sanh.values()), tax="TNDN", src="Sổ chi tiết kho; BCTC",
                docs="Biên bản kiểm kê, bảng tính giá thành", q="Giải trình chênh lệch tồn kho giữa sổ chi tiết và BCTC.", note="Năm thiếu sổ tài khoản kho không so")
        else:
            add("KH04", NODATA, missing="Sổ đủ các tài khoản kho", tax="TNDN")
        return _tiep(d, o, R, P, add)
    mat = o["ton"]
    nam = {y: ton_kho_lau.doc(d.h.tep("ton_kho", y)) for y in ys}
    lech_cd = [(y, m) for y in ys for m, v in nam[y].items() if abs(v["dkt"] + v["nht"] - v["xt"] - v["ckt"]) > 1000]
    add("KH01", RUN, bool(lech_cd), A="Mã hàng không cân đối đầu + nhập - xuất - cuối (trên 1.000 đồng)", Av=len(lech_cd),
        B="Mã không liên tục giữa hai năm (trên 1.000 đồng)", Bv=sum(1 for r in mat["lien"] if abs(r[7] - r[6]) > 1000), src="Tổng hợp nhập xuất tồn")
    nhap = sum(v["nht"] for y in ys for v in nam[y].values())
    mua = sum(x["gt"] for x in bk if x["chieu"] == "MUA")
    add("KH02", RUN, nhap - mua > p02, label="Sơ bộ", A="Nhập kho theo XNT", Av=nhap, B="Mua vào theo bảng kê", Bv=mua, M=f"nhập trừ mua: {vn(nhap - mua)}", V=max(nhap - mua, 0),
        src="XNT; bảng kê", docs="Sổ chi tiết mua hàng, phiếu nhập", note="Mua lớn hơn nhập có thể là dịch vụ, tài sản; chưa ghép từng hóa đơn")
    if tm:
        for code in ("KH03", "KH05"):
            add(code, NA_, missing="Doanh nghiệp thương mại, không tính giá thành")
    else:
        add("KH03", NODATA, missing="Định mức, sản lượng")
        add("KH05", NOIMPL, missing="Chưa tính giá thành đơn vị")
    kho_so = {y: d.h.so_cai()[y].get(d.h.cfg.get("tk_kho"), {}).get("ck") for y in ys}
    c4 = {y: (kho_so[y][0] - kho_so[y][1]) - B[y]["140"] for y in ys if kho_so[y] and y in B}
    add("KH04", RUN, any(abs(v) > 1000 for v in c4.values()), A="Tồn kho sổ trừ BCTC [140]", Av=theo_nam(lambda y: vn(c4.get(y, 0))), tax="TNDN", src="Sổ chi tiết kho; BCTC")
    lau = [x for x in mat["ds"] if x["nhom"]]
    add("KH06", RUN, bool(lau or mat["am"]), label="Sơ bộ", A="Mã hàng không xuất hoặc luân chuyển chậm", Av=len(lau), B="Mã âm cuối năm", Bv=len(mat["am"]), V=sum(x["ckt"] for x in lau),
        tax="TNDN", src="KQ2.2, KQ2_Kiem_tra_ton_kho", docs="Biên bản kiểm kê, phiếu nhập lô cũ", q="Kiểm kê và giải trình các mặt hàng nhiều năm không xuất bán.")
    xuat = {y: sum(v["xt"] for v in nam[y].values()) for y in ys}
    gv = {y: sum(l["no"] for l in d.nkc if l["y"] == y and l["tk"].startswith("632") and not l["du"].startswith("911")) for y in ys}
    c7 = {y: xuat[y] - gv[y] for y in ys}
    add("KH07", RUN, any(abs(v) > p02 for v in c7.values()), A="Giá trị xuất kho trừ phát sinh Nợ 632", Av=theo_nam(lambda y: vn(c7[y])), tax="TNDN", src="XNT; nhật ký chung")

    return _tiep(d, o, R, P, add)


def _theo_tk(ds):
    ra = collections.defaultdict(float)
    for p in ds:
        for k, v in p["du"].items():
            ra[k[:4]] += v
    return ra


def _tiep(d, o, R, P, add):
    """Các quy tắc doanh thu - giá vốn, lao động, liên kết, tuân thủ."""
    ys = d.ky
    yn = [y for y in ys if y in d.nam_nkc]
    p02 = P["P02"]
    B = o["B"]
    L = o["L"]
    tm =d.h.cfg.get("tk_kho") == "156"
    gv = {y: sum(l["no"] for l in d.nkc if l["y"] == y and l["tk"].startswith("632") and not l["du"].startswith("911")) for y in ys}

    def theo_nam(fn):
        return "; ".join(f"{y}: {fn(y)}" for y in ys)

    # ---- doanh thu - giá vốn
    if not yn:
        for code in ("DT01", "DT02", "DT03"):
            add(code, NODATA, missing="Sổ nhật ký chung hoặc sổ cái TK 511, 632", tax="TNDN")
        return _lao_dong(d, o, R, P, add, ys, tm)
    lo = o["lo"]
    lo_tong = sum(s["gv"] - s["dt"] for s in lo)
    add("DT01", RUN, bool(lo), level="Cao", label="Sơ bộ", A="Chứng từ bán có giá vốn không thấp hơn doanh thu", Av=f"{len(lo)} / {len(o['ct'])}",
        B="Doanh thu | giá vốn của nhóm", Bv=f"{vn(sum(s['dt'] for s in lo))} | {vn(sum(s['gv'] for s in lo))}", V=lo_tong, tax="TNDN", src="KQ2.2, KQ2_511_632",
        docs="Phiếu xuất kho, số lượng, đơn giá xuất, bảng giá bán, hợp đồng", q="Giải trình các chứng từ bán dưới giá vốn và cách tính đơn giá xuất kho.",
        note="Số tiền là phần giá vốn vượt doanh thu của nhóm, trước khi bù trừ chứng từ lãi"
        + ("" if not o["gop"] else ". Giá vốn thành phẩm kết chuyển gộp cuối năm ở " + ", ".join(map(str, sorted(o["gop"]))) + ": không kiểm được từng hóa đơn các năm này"))
    gk = o.get("gop_thang", {})
    thieu = [s for s in o["ct"] if bool(round(s["dt"])) != bool(round(s["gv"])) and not (o["gop"].get(s["y"]) and not round(s["gv"])) and s["y"] not in gk]
    add("DT02", RUN, bool(thieu), label="Sơ bộ", A="Chứng từ chỉ có 511 hoặc chỉ có 632", Av=len(thieu), V=sum(s["dt"] + s["gv"] for s in thieu), tax="TNDN", src="Nhật ký chung",
        note=("Giá vốn kết chuyển theo kỳ, không theo từng chứng từ bán ở " + ", ".join(f"{y} ({n} bút toán)" for y, n in sorted(gk.items()))
              + ": không ghép được doanh thu, giá vốn từng hóa đơn các năm này") if gk else None)
    d3 = {y: (sum(s["dt"] for s in o["ct"] if s["y"] == y) - L[y]["01"], gv[y] - L[y]["11"]) for y in yn if y in L}
    add("DT03", RUN, any(abs(a) > p02 or abs(b) > p02 for a, b in d3.values()), A="511 trừ [01]; 632 trừ [11]", Av="; ".join(f"{y}: {vn(a)}; {vn(b)}" for y, (a, b) in d3.items()), tax="TNDN",
        src="Nhật ký chung; BCTC", note=None if yn == ys else f"Chỉ xét năm có sổ nhật ký chung: {', '.join(map(str, yn))}")
    return _lao_dong(d, o, R, P, add, ys, tm)


def _lao_dong(d, o, R, P, add, ys, tm):
    # ---- lao động, liên kết, tuân thủ
    add("LD01", NODATA, tax="TNCN", missing="Tờ khai TNCN quý 05/KK-TNCN (hệ thống ghi đã nộp, thư mục không có tệp)")
    add("LD02", NODATA, tax="TNCN", missing="BCTC không tách chi phí lương; sổ không phát sinh TK 334")
    pl2 = []
    for y in ys:
        k = d.to_khai_nam.get(("953", y))
        if k:
            for e in (e for e in k[1].iter() if tag(e) == "PLuc_05_2_BK_QTT"):
                for c in e.iter():
                    if tag(c) == "BKeCTietCNhan":
                        v = {tag(x): (x.text or "") for x in c.iter() if len(x) == 0}
                        if v.get("ct07") and so(v.get("ct11")) >= 2_000_000 and not so(v.get("ct15")):
                            pl2.append(so(v.get("ct11")))
    add("LD03", RUN, bool(pl2), A="Người trên 05-2 từ 2 triệu không khấu trừ", Av=len(pl2), tax="TNCN", V=sum(pl2), src="Phụ lục 05-2", note="Năm không kèm phụ lục thì chưa xét được")
    dn = getattr(d, "da_nguon", None) or {}
    if dn:
        t = {y: v["tom"] for y, v in sorted(dn.items())}
        sai = sum(x["sai_ten"] + x["trung_ma"] for x in t.values())
        uq = sum(x["uq_sai"] for x in t.values())
        add("LD04", RUN, bool(sai or uq), tax="TNCN", label="Chắc",
            A="Người trên 05-1 mang mã của người khác / một mã nhiều người", Av="; ".join(f"{y}: {x['sai_ten']}/{x['trung_ma']}" for y, x in t.items()),
            B="Có thu nhập nơi khác / ủy quyền QT thay sai", Bv="; ".join(f"{y}: {x['nhieu_noi']}/{x['uq_sai']}" for y, x in t.items()),
            V=sum(x["tnct_sai_lech"] for x in t.values()), src="Tra cứu thu nhập nhiều nơi (CQT); phụ lục 05-1, 05-2",
            note="Số tiền: thu nhập chịu thuế trên các dòng bảng kê sai lệch với tra cứu. Năm có tệp tra cứu: " + ", ".join(map(str, t)))
    else:
        add("LD04", NODATA, tax="TNCN", missing="Tệp tra cứu thu nhập nhiều nguồn; phụ lục chi tiết năm cuối")
    add("LD05", NA_ if tm else NODATA, missing="Doanh nghiệp thương mại (xem dấu hiệu ngoài quy tắc về lao động)" if tm else "Sản lượng, danh sách BHXH", tax="TNCN")
    for code in ("LK01", "LK02"):
        add(code, NODATA, missing="Phụ lục giao dịch liên kết (IN12)", tax="TNDN")
    add("LS01", NOIMPL, missing="Dữ liệu TMS mới nạp thô")
    p = next(d.h.goc.glob("1.*/1.3*/Nghia_vu*"), None)
    tre = None
    if p:
        for t, rows in tv.cac_sheet(p):
            if t == "Chi_tiet":
                H = rows[0]
                i, j = H.index("Tên kỳ tính thuế"), H.index("Số ngày nộp quá hạn")
                ds = [r for r in rows[1:] if any(str(y) in str(r[i]) for y in ys)]
                tre = (len(ds), sum(1 for r in ds if so(r[j]) > 0))
    if tre and tre[0]:
        add("LS02", RUN, tre[1] > 0, A="Tờ khai nộp quá hạn", Av=tre[1], B="Kỳ khai trong niên độ", Bv=tre[0], src="Nghĩa vụ kê khai (TMS)",
            note="Chỉ xét chậm nộp tờ khai; chưa xét nợ thuế, kết luận kiểm tra kỳ trước")
    else:
        add("LS02", NOIMPL, missing="Chưa đọc được dữ liệu nghĩa vụ kê khai")
    return R


def TH_loai(d):
    """Khóa (số, MST, ngày) của hóa đơn đã bị hủy hoặc thay thế."""
    import lap_kq1
    return {(tv.so_hd(x["So_HD"]), tv.mst(x["MST_DoiTac_chuan"]), x["Ngay_HD"]) for x in lap_kq1.in01(d.h) if x["Tinh_vao_tong"] != "Có"}
