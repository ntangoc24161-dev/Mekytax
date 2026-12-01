"""Lệnh 3: KQ3 kết luận (80 quy tắc, 28 tiêu chí) và hai file GĐ3 cho THANH_SEN 3603403068, kỳ 2024-2025."""
import datetime as dt
import shutil
import sys
from collections import defaultdict
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import kq3_data as K
from kq3_data import f, vn, pc, m, k

YEARS = (2024, 2025)
MAU = m.b.MAU
OUT = k.OUT
SUF = "3603403068_2024-2025_v2.xlsx"
SUF3 = SUF.replace("_v2.", "_v9.")
DST3 = OUT / f"KQ3_Ket_luan_danh_gia_{SUF3}"
DSTD = OUT / f"KQ3_Danh_gia_Dau_hieu_Bat_thuong_{SUF3}"
DSTG = OUT / f"KQ3_NNT_Giai_trinh_Chi_tiet_{SUF3}"
OLD3 = OUT / f"KQ3_Ket_luan_danh_gia_{SUF.replace('_v2.', '_v8.')}"
BO = MAU / "Bo_bieu_mau_chuan_phan_tich_ho_so_thue.xlsx"
K1, K21, K22 = "KQ1.1/KQ1.2 v2", "KQ2.1 v2", "KQ2.2 v2"
RUN, NODATA, HOLD, NOIMPL = "ĐÃ_CHẠY", "KHÔNG_ĐỦ_DỮ_LIỆU", "TREO", "CHƯA_TRIỂN_KHAI"
LV = {"Cao": 3, "Trung bình": 2, "Thấp": 1, "Thông tin": 0}
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def catalog():
    wb = openpyxl.load_workbook(BO, read_only=True, data_only=True)
    rules = {}
    for r in wb["04_Quy_tac_rui_ro"].iter_rows(values_only=True):
        if r and r[0] and len(str(r[0])) == 4 and str(r[0])[:2].isalpha() and str(r[0])[2:].isdigit():
            rules[r[0]] = dict(name=r[2], level=r[7], check=r[8], thr=r[4])
    tc = []
    for r in wb["08_Master_28TC"].iter_rows(values_only=True):
        if r and str(r[0] or "").startswith("TC") and str(r[0])[2:].isdigit() and int(str(r[0])[2:]) <= 28:
            mapped = [x for x in r[7:10] if x and str(x)[:2].isalpha() and len(str(x)) == 4]
            tc.append(dict(id=f"TC{int(str(r[0])[2:]):02d}", name=r[1], cls=r[2], thr=r[3], sug=r[6], rules=mapped))
    feas = openpyxl.load_workbook(OUT / f"KQ1.3_Danh_gia_ho_so_{SUF}", read_only=True, data_only=True)["KQ1_Kha_nang_phan_tich"]
    files, order = {}, []
    for r in feas.iter_rows(values_only=True):
        if r and r[0] in rules:
            files[r[0]] = r[5]
            order.append(r[0])
    assert len(order) == 80 and len(rules) == 80 and len(tc) == 28, (len(order), len(rules), len(tc))
    return rules, tc, files, order


def khau_hao():
    """Tính lại khấu hao bằng script của skill khau-hao-tscđ; đọc bản chuyển xlsx của sổ công ty."""
    skill = OUT.parents[1] / "skills" / "khau-hao-tscđ" / "scripts"
    sys.path.insert(0, str(skill))
    sys.dont_write_bytecode = True
    import kiem_khau_hao as kk
    tep = next((OUT / "_script" / "xls2xlsx").glob("*2025_So_tai_san_co_dinh.xlsx"))
    ds = kk.doc_bang(kk.doc_dong(tep), "Mã TSCĐ", "Nguyên giá")
    wb = openpyxl.load_workbook(OUT / "NKC_Doi_chieu_3603403068_2024-2025.xlsx", read_only=True, data_only=True)["Doi_chieu_So_Cai"]
    tk214 = {int(r[0]): float(r[6]) for r in wb.iter_rows(values_only=True) if str(r[1]) == "214"}
    so_kh = {y: sum(kk.khau_hao_nam(kk.so(x["gia tri tinh kh"]), kk.so(x["thoi gian sd (thang)"]), kk.ngay(x["ngay bat dau tinh kh"]), y) for x in ds)
             for y in YEARS}
    kq, tong = kk.kiem_tscd(ds, 2025, {"OTOTOYOTA": "D1", "DT": "E2", "TIVIXR-85X90L": "E3"}, kk.doc_khung())
    so_kh[2025] = tong
    lech = list(kq) + [("KH07", y) for y in YEARS if abs(so_kh[y] - tk214[y]) > 5]
    assert len(ds) == 3, len(ds)
    return dict(so=so_kh, tk214=tk214, lech=lech)


def evaluate(d):
    R = {}

    def add(code, status, found=None, **kw):
        assert code not in R, code
        R[code] = dict(status=status,
                       result=("Có phát hiện" if found else "Không phát hiện") if status == RUN else "Chưa kết luận", **kw)

    tk, bs, pl = d["tk"], d["bs"], d["pl"]
    inv, bk = d["inv"], d["bk"]
    Q = [(y, q) for y in YEARS for q in range(1, 5)]

    def qsum(rows, y, q, col):
        return sum(f(x[col]) for x in rows if int(x["Nam"]) == y and int(x["Quy"]) == q)

    def diffs(rows, tag, col, tol):
        out = []
        for y, q in Q:
            v = qsum(rows, y, q, col) - f(tk[(y, q)][tag])
            if abs(v) > tol:
                out.append((y, q, v))
        return out

    def txt(lst):
        return "; ".join(f"Q{q}/{y}: {vn(v)}" for y, q, v in lst) or "không chênh"

    def ratio(a, b):
        return a / b if b else 0

    dt_ = {y: pl[y]["10"] for y in YEARS}
    rate = {y: ratio(pl[y]["11"], dt_[y]) for y in YEARS}

    # ---- chất lượng dữ liệu
    add("DQ01", RUN, True, level="Thông tin", label="Chắc", A="Nguồn còn thiếu", Av="IN06, IN12, sao kê NH, tờ khai TNCN quý",
        src="KQ1.3 v2, sheet KQ1_Kiem_ke")
    add("DQ02", RUN, False, A="Dòng tổng cộng lẫn trong IN02", Av=0, src=f"{K1}, IN02_BangKe (đã loại dòng cộng, khớp dòng tổng nguồn)")
    add("DQ03", RUN, bool(d["bad_mst"]), label="Chắc", A="Dòng bảng kê MST không đủ 10 hoặc 13 số", Av=len(d["bad_mst"]),
        V=sum(f(x["GT_chua_thue"]) for x in d["bad_mst"]), src=f"{K1}, IN02_BangKe, cột MST_chuan",
        docs="Bảng kê gốc, tra cứu MST")
    add("DQ04", RUN, True, label="Chắc", A="Dòng bảng kê không có ký hiệu hóa đơn", Av=len(d["no_sym"]), B="Tổng dòng IN02",
        Bv=len(d["all02"]), src=f"{K1}, IN02_BangKe, cột Ky_hieu_HD", docs="Bảng kê có ký hiệu hóa đơn",
        note="Đối chiếu bảng kê - HĐĐT đang ghép theo số hóa đơn và MST, có thể ghép nhầm")
    add("DQ05", RUN, bool(d["dup"]), A="Nhóm dòng trùng (chiều, số HĐ, MST, ngày, giá trị)", Av=len(d["dup"]), src=f"{K1}, IN02_BangKe")
    add("DQ06", NODATA, missing="Bảng kê không ghi kỳ kê khai của từng hóa đơn")
    ex = d["excl_in_bk"]
    add("DQ07", RUN, bool(ex), label="Sơ bộ", A="Dòng bảng kê trỏ tới HĐ bị loại trên HĐĐT", Av=len(ex),
        V=sum(abs(f(x["GT_chua_thue"])) for x, _ in ex), src=f"{K1}, IN01_HDDT cột Tinh_vao_tong; IN02_BangKe",
        docs="HĐ gốc, HĐ thay thế/điều chỉnh, biên bản",
        note="Chỉ xét HĐ đã bị thay thế (mã 4) hoặc đã hủy (mã 6)",
        q="Giải trình hóa đơn đã hủy hoặc đã bị thay thế nhưng vẫn nằm trên bảng kê.")
    add("DQ08", NOIMPL, missing="Chưa so số dòng bản bổ sung với bản trước")

    # ---- GTGT
    g1 = diffs(inv["BAN"], "ct34", "GT_chua_thue", 1000)
    add("GT01", RUN, bool(g1), label="Sơ bộ", A="Doanh thu HĐĐT trừ [34]", Av=txt(g1), thr="P02 = 1.000", tax="GTGT",
        V=sum(abs(v) for *_, v in g1), src=f"{K21}, KQ2_Doi_chieu_GTGT, Phần II", docs="Tờ khai, HĐ bán ra theo quý",
        note="Bản v3 báo chênh 87.739.000 do loại nhầm hóa đơn thay thế", q="Giải trình chênh doanh thu HĐĐT so tờ khai.")
    g2 = diffs(bk["BAN"], "ct34", "GT_chua_thue", 1000)
    add("GT02", RUN, bool(g2), A="Doanh thu bảng kê trừ [34]", Av=txt(g2), thr="P02 = 1.000", tax="GTGT", src=f"{K21}, KQ2_Doi_chieu_GTGT")
    g3h, g3b = diffs(inv["BAN"], "ct35", "Thue_GTGT", 100), diffs(bk["BAN"], "ct35", "Thue_GTGT", 100)
    add("GT03", RUN, bool(g3h or g3b), label="Sơ bộ", A="Thuế HĐĐT trừ [35]", Av=txt(g3h), B="Thuế bảng kê trừ [35]", Bv=txt(g3b),
        thr="P01 = 100", tax="GTGT", V=sum(abs(v) for *_, v in g3h), src=f"{K21}, KQ2_Doi_chieu_GTGT, Phần II cột C, E, G",
        docs="HĐ bán ra Q3/2024 và Q2/2025, bảng tính thuế suất", q="Giải trình thuế đầu ra Q3/2024 trên HĐĐT thấp hơn tờ khai 15.188.600.")
    for code, tag, col, tol, tname, pname in (("GT04", "ct23", "GT_chua_thue", 1000, "[23]", "P02 = 1.000"),
                                              ("GT05", "ct24", "Thue_GTGT", 100, "[24]", "P01 = 100")):
        h, b_ = diffs(inv["MUA"], tag, col, tol), diffs(bk["MUA"], tag, col, tol)
        add(code, RUN, bool(h or b_), label="Sơ bộ", A=f"HĐĐT mua vào trừ {tname}", Av=txt(h), B=f"Bảng kê trừ {tname}", Bv=txt(b_),
            thr=pname, tax="GTGT", V=sum(abs(v) for *_, v in h), src=f"{K21}, KQ2_Doi_chieu_GTGT, Phần III dòng 156-165",
            docs="Bảng kê, HĐĐT mua vào theo quý, tờ khai bổ sung", note="Số tiền liên quan là tổng trị tuyệt đối chênh lệch HĐĐT theo quý, không phải số thuế truy thu",
            q=f"Giải trình chênh lệch giữa HĐĐT mua vào và chỉ tiêu {tname} các quý, nhất là Q4/2025.")
    months = []
    for y in YEARS:
        for mo in range(1, 13):
            a = sum(f(x["Thue_GTGT"]) for x in bk["MUA"] if int(x["Nam"]) == y and int(x["Thang"]) == mo)
            b_ = sum(t["no"] for t in d["so_cai"][y]["133"]["txn"] if t["gs"].month == mo)
            if abs(a - b_) > 100:
                months.append((y, mo, a - b_))
    add("GT06", RUN, bool(months), label="Sơ bộ", A="Số tháng bảng kê khác phát sinh Nợ 133", Av=len(months), thr="P01 = 100", tax="GTGT",
        V=sum(abs(v) for *_, v in months), M="; ".join(f"T{mo}/{y}: {vn(v)}" for y, mo, v in months)[:600],
        src=f"{K1}, IN02_BangKe; sổ cái S03b TK 133", docs="Sổ cái 133, bảng kê theo tháng", note="Chênh có thể do hạch toán lệch tháng; tổng trị tuyệt đối theo tháng")
    for code, rows, label_, lv, tail in (("GT07", d["only_bk"], "Dòng mua vào chỉ có trên bảng kê", "Cao", "HĐ gốc, tra cứu HĐĐT, chứng từ thanh toán"),
                                         ("GT08", d["only_hd"], "Dòng mua vào chỉ có trên HĐĐT", "Trung bình", "Sổ theo dõi HĐ chưa kê khai, kỳ kê khai thực tế")):
        add(code, RUN, bool(rows), label="Sơ bộ", A=label_, Av=len(rows), V=sum(abs(f(x["GT_chua_thue"])) for x in rows), tax="GTGT",
            src=f"{K21}, KQ2_NCC_mua_vao cột I", docs=tail, note=f"Ghép theo số HĐ và MST, sau đó theo ngày và số tiền, rồi theo MST, tiền, ngày lệch tối đa 5 ({d['fuzzy']} dòng ghi khác số hoặc MST). Bảng kê thiếu ký hiệu HĐ"
            + "".join(f". HĐ công ty ghi số {a['So_HD']} thực tế là HĐĐT số {h['So_HD']} ({vn(f(a['GT_chua_thue']))}), không tính là thiếu" for a, h in d["renum"]),
            q=f"Giải trình {label_.lower()}.")
    add("GT09", RUN, bool(d["mism"]), label="Sơ bộ", A="Hóa đơn cùng số, cùng MST nhưng lệch tiền", Av=len(d["mism"]), tax="GTGT",
        V=sum(abs(a - b_) for *_, a, b_ in d["mism"]), src=f"{K1}, IN01_HDDT và IN02_BangKe", docs="HĐ gốc, HĐ điều chỉnh",
        note="Một phần có thể do nhiều hóa đơn trùng số khác ký hiệu")
    rates = [(y, q, f(tk[(y, q)]["ct35"]) / f(tk[(y, q)]["ct34"])) for y, q in Q if f(tk[(y, q)]["ct34"])]
    odd = [(y, q, r) for y, q, r in rates if not (abs(r - 0.08) < 0.0005 or abs(r - 0.10) < 0.0005)]
    add("GT10", RUN, bool(odd), label="Sơ bộ", A="Thuế suất bình quân [35]/[34] ngoài 8% và 10%", Av="; ".join(f"Q{q}/{y}: {pc(r)}" for y, q, r in odd) or "không có",
        thr="Bảng thuế suất sheet 05: 8% trong 2024-2025", tax="GTGT", src=f"{K21}, KQ2_Doi_chieu_GTGT Phần I",
        docs="HĐ bán ra Q3/2024", note="Có thể do trộn hàng 8% và 10%; xem từng hóa đơn")
    c152 = {y: bs[y]["152"] for y in YEARS}
    c43 = {y: f(tk[(y, 4)]["ct43"]) for y in YEARS}
    diff11 = {y: c152[y] - c43[y] for y in YEARS}
    add("GT11", RUN, any(abs(v) > 100 for v in diff11.values()), label="Sơ bộ", period="2024", A="BCTC [152]", Av=f"2024: {vn(c152[2024])}; 2025: {vn(c152[2025])}",
        B="[43] Q4", Bv=f"2024: {vn(c43[2024])}; 2025: {vn(c43[2025])}", M=f"2024 chênh {vn(diff11[2024])}; 2025 chênh {vn(diff11[2025])}", tax="GTGT",
        V=abs(diff11[2024]), src=f"BCTC {d['bctc_file'][2024]}; tờ khai GTGT Q4",
        ref="Chênh 2024 đúng bằng thuế HĐ bán C24TTS số 3 (138.976.704) bị loại trên HĐĐT; cần xác minh có liên quan không",
        docs="Sổ cái 133, HĐ C24TTS số 3 và hóa đơn thay thế", q="Giải trình chênh giữa thuế GTGT còn được khấu trừ trên BCTC 2024 và tờ khai Q4/2024.")
    limit = {y: 0.1 * (bs[y]["140"] + bs[y]["220"]) for y in YEARS}
    add("GT12", RUN, any(c43[y] > limit[y] for y in YEARS), A="[43] Q4", Av=f"{vn(c43[2024])}; {vn(c43[2025])}", B="10% x (HTK + TSCĐ)",
        Bv=f"{vn(limit[2024])}; {vn(limit[2025])}", thr="P09 = 10%", tax="GTGT", src="BCTC [140], [220]; tờ khai Q4")
    add("GT13", RUN, any(f(tk[key]["ct26"]) > 0 for key in tk), A="[26] doanh thu không chịu thuế", Av=0, tax="GTGT", src="Tờ khai GTGT 8 quý")
    bs_k = [(y, q) for y, q in Q if str(tk[(y, q)]["Loai_TK"]).startswith("B")]
    add("GT14", RUN, True, level="Thông tin", label="Chắc", A="Quý có tờ khai bổ sung đang hiệu lực", Av=", ".join(f"Q{q}/{y}" for y, q in bs_k), tax="GTGT",
        B="[22] Q3/2024 so [43] Q2/2024 bổ sung", Bv=f"{vn(f(tk[(2024, 3)]['ct22']))} so {vn(f(tk[(2024, 2)]['ct43']))}",
        V=abs(f(tk[(2024, 2)]["ct43"]) - f(tk[(2024, 3)]["ct22"])), src="Tờ khai GTGT (IN03)",
        note="Tờ khai bổ sung Q2/2024 đổi số còn được khấu trừ nhưng Q3/2024 không chuyển số mới; tính lại đến Q4/2025 cao hơn [43] khoảng 124 triệu. Cần xác minh",
        docs="Tờ khai bổ sung Q2/2024 và bản giải trình", q="Giải trình vì sao [22] Q3/2024 không bằng [43] của tờ khai bổ sung Q2/2024.")
    pos = sum(f(tk[key]["ct43"]) > 0 for key in Q)
    add("GT15", RUN, pos >= 4 or any(f(tk[key]["ct42"]) > 0 for key in Q), label="Chắc", A="Số quý liên tiếp [43] > 0", Av=pos, thr="P22 = 4 quý", tax="GTGT",
        V=c43[2025], src="Tờ khai GTGT 8 quý, [43]", ref="[42] đề nghị hoàn = 0", docs="Sổ 133, HĐ đầu vào giá trị lớn",
        q="Giải trình nguyên nhân thuế đầu vào còn được khấu trừ kéo dài.")
    add("GT16", HOLD, missing="Chưa ghép được thanh toán không dùng tiền mặt: chỉ có sổ tiền gửi, chưa có sao kê ngân hàng")

    # ---- TNDN, BCTC
    tn1 = {y: pl[y]["01"] - sum(f(tk[(y, q)]["ct34"]) for q in range(1, 5)) for y in YEARS}
    add("TN01", RUN, any(abs(v) > 1000 for v in tn1.values()), A="BCTC [01] trừ tổng [34]", Av=f"2024: {vn(tn1[2024])}; 2025: {vn(tn1[2025])}", thr="P02 = 1.000",
        tax="TNDN", src="BCTC (2025 bản công ty ký 15/09/2026); tờ khai GTGT",
        note="BCTC 2024 nộp lần đầu ghi doanh thu 9.888.903.035, bản sau 8.151.694.235")
    tn2 = {y: d["tndn"][y] - sum(f(x["GT_chua_thue"]) for x in inv["BAN"] if int(x["Nam"]) == y) for y in YEARS}
    add("TN02", RUN, any(abs(v) > 1000 for v in tn2.values()), label="Sơ bộ", A="Doanh thu TNDN (PL 03-1A [04]) trừ HĐĐT",
        Av=f"2024: {vn(tn2[2024])}; 2025: {vn(tn2[2025])}", thr="P02 = 1.000", tax="TNDN", V=abs(tn2[2025]), src=f"{K21}, KQ2_Doi_chieu_GTGT dòng 160, 165",
        docs="Tờ khai TNDN, HĐ bán ra", q="Giải trình chênh doanh thu TNDN so với HĐĐT.")
    gm = {y: ratio(pl[y]["20"], dt_[y]) for y in YEARS}
    add("TN03", RUN, any(v < 0.05 for v in gm.values()), A="Biên lãi gộp", Av=f"2024: {pc(gm[2024])}; 2025: {pc(gm[2025])}", thr="P17 = 5%", tax="TNDN",
        src="BCTC [20]/[10]", note="BCTC 2025 trong dữ liệu cơ quan thuế (31/03/2026) cho biên 4,94%, dưới ngưỡng")
    add("TN04", RUN, rate[2025] > 0.92 or rate[2025] > rate[2024] + 0.02, label="Sơ bộ", period="2025", A="Giá vốn / DT thuần", Av=f"2024: {pc(rate[2024])}; 2025: {pc(rate[2025])}",
        thr="P18 = 92% hoặc tăng trên 2 điểm so năm trước (tạm - ngưỡng mặc định 2%)", tax="TNDN", src="BCTC [11]/[10]",
        note="Sơ bộ - chưa so ngành. Theo BCTC ở cơ quan thuế tỷ lệ 2025 là 95,06%", docs="Bảng tính giá thành 2025, định mức",
        q="Giải trình tỷ lệ giá vốn 2025 tăng so với 2024.")
    inv_r = {y: ratio(bs[y]["140"] + bs[y]["240"], pl[y]["01"]) for y in YEARS}
    add("TN05", RUN, any(v > 0.3 for v in inv_r.values()), label="Sơ bộ", A="(HTK + XDCB dở dang) / DT", Av=f"2024: {pc(inv_r[2024])}; 2025: {pc(inv_r[2025])}",
        thr="P05 = 30%", tax="TNDN", V=bs[2025]["140"] + bs[2025]["240"], src="BCTC [140], [240], [01]",
        docs="Biên bản kiểm kê, chi phí dở dang theo hợp đồng, nghiệm thu", q="Giải trình chi phí dở dang cuối 2025 theo từng hợp đồng và thời điểm nghiệm thu.")
    adv = {y: ratio(bs[y]["312"], pl[y]["01"]) for y in YEARS}
    add("TN06", RUN, any(v > 0.05 for v in adv.values()), label="Sơ bộ", A="Người mua trả trước [312] / DT", Av=f"2024: {pc(adv[2024])}; 2025: {pc(adv[2025])}",
        thr="P06 = 5%", tax="TNDN", V=bs[2025]["312"], src="BCTC [312], [01]", docs="Hợp đồng, biên bản nghiệm thu, tiến độ thanh toán",
        q="Giải trình khoản người mua trả trước, công việc nào đã hoàn thành nhưng chưa xuất hóa đơn.")
    dtc = {y: bs[y]["318"] + bs[y]["336"] for y in YEARS}
    add("TN07", RUN, any(v > 0 for v in dtc.values()), A="Doanh thu chưa thực hiện", Av=0, tax="TNDN", src="BCTC [318], [336]")
    add("TN08", RUN, any(bs[y]["315"] > 0 for y in YEARS), A="Chi phí phải trả [315]", Av=bs[2025]["315"], tax="TNDN", src="BCTC [315]")
    add("TN09", RUN, bs[2025]["242"] > 0, label="Sơ bộ", period="2025", level="Thấp", A="XDCB dở dang [242]", Av=bs[2025]["242"], tax="TNDN",
        V=bs[2025]["242"], thr="Quy tắc không có ngưỡng số", src="BCTC 2025 [242]", docs="Hồ sơ công trình dở dang", note="Cán bộ đánh giá mức độ lớn nhỏ")
    for code in ("TN10", "TN11", "TN13", "TN16"):
        add(code, NOIMPL, missing="Chưa bóc chỉ tiêu cần thiết từ tờ khai, thuyết minh, lưu chuyển tiền")
    kh = khau_hao()
    add("TN20", RUN, bool(kh["lech"]), label="Sơ bộ", period="2024-2025", tax="TNDN", A="Hao mòn trong năm: sổ TSCĐ | TK 214",
        Av=f"2024: {vn(kh['so'][2024])} | {vn(kh['tk214'][2024])}; 2025: {vn(kh['so'][2025])} | {vn(kh['tk214'][2025])}",
        B="Nguyên giá | hao mòn lũy kế cuối 2025 (BCTC)", Bv=f"{vn(bs[2025]['222'])} | {vn(abs(bs[2025]['223']))}",
        thr="Tính lại đường thẳng theo ngày; khung TT 45; ô tô đến 9 chỗ 1,6 tỷ", src="Sổ TSCĐ, sổ CCDC công ty; NKC đối chiếu sổ cái; BCTC [222], [223]",
        docs="Đăng ký xe, hóa đơn, biên bản giao nhận, thông báo phương pháp khấu hao",
        note="3 tài sản: không thấy lệch khấu hao, không có xe vượt 1,6 tỷ, thời gian trong khung (nhóm do người phân tích chọn). 2024 tính lại từ ngày và thời gian trên sổ 2025. "
             "CẦN XEM, chưa tính vào kết quả: 'Điện thoại' 33.892.444 và 'Máy tính' 41.194.444 (7/2025, 9/2025) ghi công cụ dụng cụ dù đơn giá từ 30 triệu; "
             "xe ghi 'ô tô 5 chỗ' hiệu Hilux cần xem đăng ký xe; chưa kiểm mục đích sử dụng tài sản")
    add("TN12", RUN, any(bs[y]["139"] or bs[y]["149"] for y in YEARS), A="Dự phòng [139], [149]", Av=0, tax="TNDN", src="BCTC [139], [149]",
        note="Chỉ xét dự phòng phải thu và hàng tồn kho")
    add("TN14", NODATA, missing="IN12 và EBITDA (mẫu KQ2.1 không có sheet EBITDA)", tax="TNDN",
        note=f"Cần xem: vay ngắn hạn [320] cuối 2025 là {vn(bs[2025]['320'])} nhưng chi phí lãi vay [23] = {vn(pl[2025]['23'])}")
    add("TN15", NODATA, missing="Vốn điều lệ đăng ký", note=f"Vốn góp [411] cuối 2025: {vn(bs[2025]['411'])}")
    ap = {y: ratio(bs[y]["311"], pl[y]["01"]) for y in YEARS}
    add("TN17", RUN, any(v > 0.1 for v in ap.values()), label="Sơ bộ", A="Phải trả người bán [311] / DT", Av=f"2024: {pc(ap[2024])}; 2025: {pc(ap[2025])}",
        thr="P23 = 10% (K14)", tax="TNDN", V=bs[2025]["311"], src="BCTC [311], [01]",
        note="KQ2.2 và KQ3 cùng dùng dư Có gộp TK 331 (khớp tổng hợp công nợ theo đối tượng)", docs="Sổ chi tiết 331, đối chiếu công nợ",
        q="Giải trình số dư phải trả người bán và tuổi nợ.")
    cb = d["cash_buy"]
    them = [c for c in d["cash"] if c not in cb and (c["so"] in ("PC0298", "PC0190", "NVK00031"))]
    assert len(them) == 3, [c["so"] for c in them]
    add("TN18", RUN, bool(cb), label="Sơ bộ", A="Phiếu chi tiền mặt đạt ngưỡng cần xem tính được trừ", Av=len(cb) + len(them), thr="P10/P11", tax="TNDN",
        B="Trong đó mua hàng, thuế đầu vào | khoản khác theo N06", Bv=f"{len(cb)} phiếu; {vn(sum(c['tien'] for c in cb))} | {len(them)} phiếu; {vn(sum(c['tien'] for c in them))}",
        V=sum(c["tien"] for c in cb + them), src=f"{K22}, KQ2_Cong_no_Tien_mat mục 3a", docs="Phiếu chi, hóa đơn, chứng từ chuyển khoản, bảng lương, tờ khai lệ phí",
        note="Gồm theo N06: PC0298 chi lương 900.000.000 ghi thẳng TK 6421; PC0190 mua dịch vụ ghi TK 811; NVK00031 lệ phí trước bạ. "
             "LƯU Ý: điều kiện thanh toán không dùng tiền mặt gắn với mua hàng hóa, dịch vụ; chi lương và lệ phí cần cán bộ xét theo quy định riêng, không mặc nhiên loại",
        q="Giải trình các khoản đạt ngưỡng đã chi bằng tiền mặt (mua hàng, dịch vụ, lương, lệ phí).")
    cit = {y: ratio(pl[y]["51"], dt_[y]) for y in YEARS}
    add("TN19", RUN, pl[2025]["50"] < 0 or cit[2025] < cit[2024] - 0.02, label="Sơ bộ", period="2025", A="Thuế TNDN [51] / DT thuần", Av=f"2024: {pc(cit[2024])}; 2025: {pc(cit[2025])}",
        B="Lợi nhuận trước thuế [50]", Bv=f"2024: {vn(pl[2024]['50'])}; 2025: {vn(pl[2025]['50'])}", thr="Lỗ khi doanh thu tăng; chưa so ngành", tax="TNDN",
        V=abs(pl[2025]["50"]), src="BCTC [50], [51], [10]", docs="Quyết toán TNDN, chi phí quản lý 2025",
        q="Giải trình việc lỗ năm 2025 trong khi doanh thu tăng hơn 2,5 lần.")
    mon = defaultdict(float)
    for x in inv["BAN"]:
        mon[(int(x["Nam"]), int(x["Thang"]))] += f(x["GT_chua_thue"])
    avg = {y: sum(v for (yy, _), v in mon.items() if yy == y) / 12 for y in YEARS}
    spikes = [(y, mo, mon[(y, mo)]) for y in YEARS for mo in (3, 6, 9, 12) if mon[(y, mo)] > 2 * avg[y]]
    add("TN21", RUN, bool(spikes), label="Sơ bộ", A="Tháng cuối quý có doanh thu trên 2 lần bình quân tháng", Av="; ".join(f"T{mo}/{y}: {vn(v)}" for y, mo, v in spikes) or "không có",
        thr="2 lần bình quân (ngưỡng tạm)", tax="TNDN", V=sum(v for *_, v in spikes), src=f"{K1}, IN01_HDDT bán ra", docs="Biên bản nghiệm thu, HĐ cuối kỳ")
    sga = {y: ratio(pl[y]["25"] + pl[y]["26"], dt_[y]) for y in YEARS}
    add("TN22", RUN, abs(sga[2025] - sga[2024]) > 0.02, label="Sơ bộ", period="2025", level="Trung bình", A="(CP bán hàng + QLDN) / DT thuần", Av=f"2024: {pc(sga[2024])}; 2025: {pc(sga[2025])}",
        thr="Lệch trên 2 điểm so năm trước (tạm)", tax="TNDN", src="BCTC [25], [26], [10]", note="Sơ bộ - chưa so ngành; quy tắc thiết kế cho nhánh thương mại, công ty chủ yếu dịch vụ",
        docs="Sổ chi tiết 642")

    # ---- hóa đơn, NCC
    sup = d["sup"]
    risky = sum(s["total"] for s in sup)
    add("HD01", RUN, bool(sup), label="Sơ bộ", A="NCC mua vào thuộc sheet F0", Av=f"{len(sup)} / {d['n_sup']}", B="Giá trị mua", Bv=risky,
        thr="Thuộc sheet F0 của sổ cảnh báo", tax="GTGT", V=risky,
        src=f"{K21}, KQ2_NCC_mua_vao, IN07; sổ CVCBRR (sửa {d['risk_dates']['CVCBRR']})",
        note=f"Cán bộ chốt: danh sách mua vào chỉ so sheet F0; không tính danh sách công an và F1 (khác quyết định K2). "
             f"Công ty đang xét so F0, F1, công an: {d['nnt_records']} bản ghi. Một số NCC (gồm TM Grow) có trong danh sách công an, theo dõi riêng")
    stt = d["status"]
    have = [x for x in stt.values() if x["status"]]
    odd = [x for x in have if x["status"] != "NNT đang hoạt động"]
    late = [x for x in have if x["n_after"]]
    add("HD02", RUN, bool(late), label="Sơ bộ", A="NCC có HĐ lập từ ngày đổi trạng thái đăng ký thuế", Av=len(late),
        B="NCC không còn ở trạng thái đang hoạt động (giá trị mua)", Bv=f"{len(odd)} NCC; {vn(sum(x['gt'] for x in odd))}",
        thr="Ngày HĐ từ ngày đổi trạng thái trở đi", tax="GTGT", V=sum(x["gt_after"] for x in late),
        src=f"{K21}, KQ2_NCC_mua_vao mục IV; danh bạ trạng thái NNT thư mục 3.2 (25/11/2026)",
        note=f"Đã xét {len(have)} NCC; {len(stt) - len(have)} đối tượng không có trong danh bạ. Danh bạ ghi trạng thái lúc tải, không phải lịch sử tại ngày lập HĐ")
    share = risky / d["ncc_total"]
    add("HD03", RUN, share > 0.05, label="Sơ bộ", A="Mua từ NCC thuộc sheet F0 / tổng mua", Av=pc(share), thr="P13 = 5%", tax="GTGT", V=risky,
        src=f"{K21}, KQ2_NCC_mua_vao ô E14", docs="Như HD01")
    add("HD04", RUN, d["top5_ratio"] > 0.5, label="Chắc", A="Tỷ trọng Top-5 NCC", Av=pc(d["top5_ratio"]), thr="P14 = 50%", tax="Khác",
        V=sum(v for *_, v in d["top5"]), obj="; ".join(f"{n[:30]}" for _, n, _ in d["top5"][:3]), src=f"{K21}, KQ2_NCC_mua_vao ô E15, F15",
        docs="Hợp đồng khung, đối chiếu công nợ", q="Giải trình quan hệ với 5 nhà cung cấp lớn nhất.")
    add("HD05", NOIMPL, missing="Chưa đưa ngày đăng ký trong danh bạ vào phép tính NCC mới thành lập")
    for code in ("HD06", "HD07", "HD09"):
        add(code, NOIMPL, missing="Chưa lập phép phân tích này trong lần chạy")
    add("HD08", RUN, False, A="Người mua có trong F0/F1/công an (và bản thân NNT)", Av=0, src="IN01 bán ra; sổ CVCBRR; sổ công an")

    # ---- tiền mặt, ngân hàng, công nợ
    cl = d["clusters"]
    add("TT01", RUN, bool(cl), label="Sơ bộ", A="Cụm HĐ cùng ngày, cùng NCC đạt ngưỡng", Av=len(cl), thr="P10 = 20 triệu; P11 = 5 triệu từ 01/07/2025", tax="GTGT",
        V=sum(c["gt"] + c["thue"] for c in cl), src=f"{K22}, KQ2_Cong_no_Tien_mat mục 3b", docs="UNC, giấy báo nợ cho từng cụm",
        note="Danh sách phải xuất trình chứng từ chuyển khoản, chưa phải vi phạm. Chỉ 8 cụm (198.350.838) mà từng hóa đơn đều dưới ngưỡng (nghi chia nhỏ)", q="Cung cấp chứng từ thanh toán không dùng tiền mặt cho các cụm hóa đơn.")
    add("TT02", HOLD, missing="Chưa có sao kê ngân hàng để ghép")
    cash = d["cash"]
    add("TT03", RUN, bool(cash), label="Chắc", A="Phiếu chi tiền mặt đạt ngưỡng (không tính nộp vào ngân hàng)", Av=len(cash), tax="Khác", V=sum(c["tien"] for c in cash),
        src=f"{K22}, KQ2_Cong_no_Tien_mat mục 3a", note="Gồm 20 phiếu lương, bảo hiểm và 5 phiếu hoàn tiền khách; cần phân loại trước khi dùng", docs="Phiếu chi, bảng lương, hợp đồng")
    add("TT04", NOIMPL, missing="Chưa lập phép phân tích dòng tiền vòng")
    kh = {y: sum(f(x["So_tien"]) for x in d["refund_kh"] if x["Ngay_CT"].year == y) for y in YEARS}
    ncc = {y: sum(t["co"] for t in d["refund_ncc"] if t["gs"].year == y) for y in YEARS}
    add("TT05", RUN, True, label="Sơ bộ", A="Người mua trả trước (dư Có gộp TK 131 cuối năm)", Av=f"2024: {vn(d['bs'][2024]['312'])}; 2025: {vn(d['bs'][2025]['312'])}",
        B="Tiền trả lại: cho khách bằng quỹ | người bán trả về", Bv=f"2024: {vn(kh[2024])} | {vn(ncc[2024])}; 2025: {vn(kh[2025])} | {vn(ncc[2025])}",
        tax="TNDN", V=d["bs"][2025]["312"], src=f"{K22}, sheet KQ2_CongNo_DoiTuong; BCTC [312]", docs="Hợp đồng, biên bản thanh lý, sao kê nhận và trả tiền, biên bản đối chiếu công nợ",
        note="Liên quan TN06. Việc ghép khoản trả lại với đối tượng dựa một phần vào số tiền; chưa đối chiếu sao kê",
        q="Giải trình số dư người mua trả trước, các khoản trả lại tiền ứng cho khách và các khoản người bán hoàn tiền (hợp đồng, chứng từ, đường đi của tiền).")
    add("TT06", NODATA, missing="Chưa có sao kê và danh mục tài khoản ngân hàng đã đăng ký (K11: thiếu không phải phát hiện)")

    # ---- kho, giá thành
    add("KH01", RUN, False, A="Tồn đầu + nhập - xuất - tồn cuối (giá trị)", Av=0, src=f"{K22}, KQ2_Kho_Gia_thanh Phần 1", note="Khớp dòng tổng báo cáo và TK 152")
    nk = d["nk"]
    direct = sum(x["gt"] for x in nk["direct"])
    early = [v for v in nk["invs"] if "trước ngày" in v[11] and v[7] >= 1e7]
    add("KH02", RUN, bool(direct or early), label="Sơ bộ", A="Mua mã vật tư ghi thẳng chi phí, giá vốn, XDCB (không qua kho)", Av=vn(direct),
        B="HĐ từ 10 triệu ghi nhập kho trước ngày hóa đơn", Bv=f"{len(early)} HĐ; {vn(sum(v[7] for v in early))}", tax="TNDN", V=direct,
        src=f"{K22}, sheet KQ2_NhapKho_HoaDon mục A, B, C", docs="Phiếu nhập, biên bản giao nhận, phiếu xuất, hồ sơ công trình sử dụng vật tư",
        note=f"Nhập kho theo XNT khớp sổ mua ghi TK 152 từng mã, hai năm. Phần không qua kho thuộc năm 2025. Chưa đối chiếu mặt hàng với HĐ gốc",
        q="Giải trình vật tư mua ghi thẳng chi phí, không nhập kho, và các hóa đơn lập sau ngày ghi nhập kho.")
    add("KH03", NODATA, missing="Định mức và sản lượng")
    htk = {y: d["so_cai"][y]["152"]["ck"][0] + d["so_cai"][y]["154"]["ck"][0] - bs[y]["140"] for y in YEARS}
    add("KH04", RUN, any(abs(v) > 1000 for v in htk.values()), A="TK 152 + 154 trừ BCTC [140]", Av=f"2024: {vn(htk[2024])}; 2025: {vn(htk[2025])}", thr="P02", tax="TNDN",
        src="Sổ cái; BCTC", note="BCTC 2025 ở cơ quan thuế ghi HTK 9.461.170.832, chênh 2.809.079.975 so sổ. Cờ lệch tại KQ2.2 là do công thức mẫu không cộng TK 154")
    add("KH05", NODATA, missing="Số lượng sản phẩm, giá thành đơn vị")
    neg = sum(len(d["stock"][y]["neg"]) for y in YEARS)
    add("KH06", RUN, neg > 0, A="Mặt hàng tồn âm", Av=neg, src=f"{K1}, IN09", note="Tồn cuối 2025 của kho vật tư bằng 0 (xuất 18.727.225.495 trong năm); cần xem phiếu xuất cuối năm")
    add("KH07", HOLD, missing="Công ty dịch vụ, không có XNT thành phẩm để so giá vốn")

    # ---- doanh thu, giá vốn
    t = d["contracts"]
    loss = [r for r in t if r["dt"] and r["gv"] and r["dt"] <= r["gv"]]
    add("DT01", RUN, bool(loss), label="Sơ bộ", period="2025", obj="; ".join(r["ma"] for r in loss), A="Doanh thu hợp đồng lỗ", Av=sum(r["dt"] for r in loss),
        B="Giá vốn nghiệm thu", Bv=sum(r["gv"] for r in loss), M=sum(r["dt"] - r["gv"] for r in loss), thr="Lãi gộp <= 0", tax="TNDN",
        V=sum(r["gv"] - r["dt"] for r in loss), src=f"{K22}, KQ2_511_632 bảng II", docs="Hợp đồng 23/2024/DHNGL-TS, nghiệm thu, dự toán",
        q="Giải trình hợp đồng 23/2024/DHNGL-TS có giá vốn cao hơn doanh thu.")
    ws = openpyxl.load_workbook(k.DST, read_only=True, data_only=True)["KQ2_511_632"]
    un = [r for r in ws.iter_rows(min_row=20, values_only=True) if r[6] in ("KHÔNG_CÓ_632", "KHÔNG_CÓ_511")]
    udt = sum(f(r[3]) for r in un)
    ugv = sum(f(r[4]) for r in un)
    far = [r for r in un if "gần giống" not in str(r[8] or "") and r[1] != "Giá vốn ghi thẳng TK 632"]
    fdt = sum(f(r[3]) for r in far)
    add("DT02", RUN, bool(un), label="Sơ bộ", A="Doanh thu không ghép được giá vốn, không có mã gần giống", Av=fdt,
        B="Trước khi tách các cặp mã gần giống", Bv=f"doanh thu {vn(udt)}; giá vốn {vn(ugv)}", M=f"{len(un)} dòng chưa ghép", tax="TNDN", V=fdt,
        src=f"{K22}, KQ2_511_632 cột G, I", docs="Danh mục hợp đồng, phụ lục, nghiệm thu, bảng tập hợp chi phí",
        note="Các cặp mã gần giống (HD12 và 12/HĐKT; 04/2025 HĐKT và KĐKT; 24/2024; 704) CHỜ cán bộ xác nhận, chưa gộp. Nếu HD12 là một thì hợp đồng lỗ 31,3 triệu",
        q="Lập bảng đối chiếu mã hợp đồng giữa sổ doanh thu 511 và bảng tập hợp chi phí.")
    d3 = {y: (d["so_cai"][y]["511"]["cs"][1] - pl[y]["01"], d["so_cai"][y]["632"]["cs"][0] - pl[y]["11"]) for y in YEARS}
    add("DT03", RUN, any(abs(a) > 1000 or abs(b_) > 1000 for a, b_ in d3.values()), A="511 trừ [01]; 632 trừ [11]", Av="2024 và 2025 đều bằng 0", thr="P02", tax="TNDN",
        src="Sổ cái; BCTC", note="BCTC 2025 ở cơ quan thuế ghi giá vốn 20.115.352.946, cao hơn sổ 1.662.412.583")

    tn = d["tncn"]
    tnct = {y: sum(x["tnct"] for x in tn[y]["a"] + tn[y]["c"]) for y in YEARS}
    s334 = {y: d["so_cai"][y]["334"]["cs"][1] for y in YEARS}
    add("LD01", NODATA, tax="TNCN", missing="Tờ khai TNCN quý 05/KK-TNCN 2024-2025",
        note=f"Đã có quyết toán: thu nhập chịu thuế 2024 {vn(tnct[2024])}; 2025 {vn(tnct[2025])}")
    add("LD02", NODATA, tax="TNCN", missing="Chi phí lương trên BCTC (BCTC không tách chỉ tiêu này)",
        note=f"Tham khảo sổ cái: phát sinh Có TK 334 2024 {vn(s334[2024])} so TNCT {vn(tnct[2024])}; 2025 {vn(s334[2025])} so {vn(tnct[2025])}. "
             f"Cần bảng lương để kết luận")
    nw = {y: [x for x in tn[y]["c"] if not x["thue"]] for y in YEARS}
    add("LD03", RUN, any(nw.values()), label="Sơ bộ", period="2024", A="Người trên phụ lục 05-2 không bị khấu trừ 10%",
        Av=f"2024: {len(nw[2024])}; 2025: {len(nw[2025])}", B="Thu nhập chịu thuế của nhóm này", Bv=sum(x["tnct"] for y in YEARS for x in nw[y]),
        thr="P19 = 10% (khi không có cam kết 02/CK-TNCN)", tax="TNCN", V=sum(x["tnct"] for y in YEARS for x in nw[y]),
        src=f"{K21}, KQ2_TNCN_LD2; phụ lục 05-2/BK-QTT-TNCN", docs="Cam kết 02/CK-TNCN, hợp đồng, chứng từ chi trả, chấm công",
        note=f"Chưa biết có cam kết hay không; {sum(1 for x in d['parts']['risk'] if x['bk'] == '05-2' and x['other'])} người trong nhóm có thu nhập nơi khác cùng năm. "
             f"Số tiền là thu nhập chịu thuế, không phải số thuế truy thu. 05-1 năm 2025 có {sum(1 for x in d['parts']['risk'] if x['bk'] == '05-1' and x['nam'] == 2025)} người không có bảo hiểm được trừ",
        q="Cung cấp cam kết 02/CK-TNCN và hồ sơ của 21 người trên phụ lục 05-2 năm 2024 không bị khấu trừ thuế.")
    iss = d["id_issues"]
    other = sum(1 for p_ in d["multi"] if p_["noi_khac"] > 0)
    mst_diff = sum(1 for w in d["parts"]["wrong"] if any("MST trên quyết toán khác" in e for e in w["errs"]))
    add("LD04", RUN, bool(iss) or other > 0, label="Sơ bộ", A="CCCD đứng tên người khác giữa quyết toán và tra cứu", Av=len(iss),
        B="Dòng người-năm có thu nhập nơi khác", Bv=other, M=f"{mst_diff} người MST trên quyết toán khác MST tra cứu", tax="TNCN",
        V=sum(i["tnct"] for i in iss), obj="; ".join(f"{i['ten']} (CCCD {i['cccd']})" for i in iss),
        src=f"{K21}, KQ2_TNCN_LD2 Phần II, V, VI; tra cứu đa nguồn thư mục 3.3",
        docs="CCCD gốc, hợp đồng, chứng từ chi trả, chấm công, xác nhận của người lao động",
        note="2024: quyết toán ghi Nguyễn Bá Phong và Dương Tấn Phát, tra cứu ghi hai CCCD này là Nguyễn Công Cảnh và Nguyễn Trọng Ánh. Chưa đủ kết luận khai khống",
        q="Giải trình danh tính người nhận thu nhập: Nguyễn Bá Phong (CCCD 034092020241), Dương Tấn Phát (CCCD 001096008167) và các trường hợp MST không thống nhất.")
    add("LD05", NODATA, tax="TNCN", missing="Sản lượng, chấm công, danh sách BHXH")
    for code in ("LK01", "LK02"):
        add(code, NODATA, missing="IN12 (giao dịch liên kết)", tax="TNDN")
    for code in ("LS01", "LS02"):
        add(code, NOIMPL, missing="IN14 mới nạp thô, chưa chuẩn hóa cột")
    return R


def font(bold=False, color="000000", size=10):
    return Font(name="Times New Roman", size=size, bold=bold, color=color)


def score(r, rule):
    if r["result"] != "Có phát hiện":
        return None, None, None
    level = r.get("level") or rule["level"]
    v = r.get("V") or 0
    s = 3 if v >= 100_000_000 else 2 if v >= 10_000_000 else 1
    return level, s, LV[level] * s


def changed(code, r, level):
    """So trạng thái, kết quả, mức, số tiền với bản v8."""
    if not hasattr(changed, "old"):
        ws = openpyxl.load_workbook(OLD3, read_only=True, data_only=True)["KQ3"]
        changed.old = {row[3]: (row[14], row[15], row[17], row[21]) for row in ws.iter_rows(min_row=10, values_only=True) if row[3]}
    o = changed.old[code]
    n = (r["status"], r["result"], level, r.get("V") if r["result"] == "Có phát hiện" else None)
    parts = []
    for name, a, b in zip(("trạng thái", "kết quả", "mức", "số tiền"), o, n):
        same = abs(float(a) - float(b)) < 1 if isinstance(a, (int, float)) and isinstance(b, (int, float)) else (a or None) == (b or None)
        if not same:
            sa = vn(a) if isinstance(a, (int, float)) else a or "trống"
            sb = vn(b) if isinstance(b, (int, float)) else b or "trống"
            parts.append(f"{name}: {sa} → {sb}")
    return "Đổi so v8: " + "; ".join(parts) if parts else "Không đổi so v8"


def fill_kq3(d, R, rules, tcs, files, order):
    shutil.copy2(MAU / "KQ3_Ket_luan_danh_gia.xlsx", DST3)
    wb = openpyxl.load_workbook(DST3)
    ws = wb["KQ3"]
    tc_of = defaultdict(list)
    for t in tcs:
        for c in t["rules"]:
            tc_of[c].append(t["id"])
    cnt_s, cnt_l = defaultdict(int), defaultdict(int)
    rows = []
    for i, code in enumerate(order):
        rule, r = rules[code], R[code]
        level, s, point = score(r, rule)
        cnt_s[r["status"]] += 1
        if level:
            cnt_l[level] += 1
        found = r["result"] == "Có phát hiện"
        period = r.get("period", "2024-2025")
        high = found and level in ("Cao", "Trung bình")
        file_ = files.get(code) or "Trực tiếp"
        vals = {
            "A": f"{code}|3603403068|{period}", "B": file_, "C": code[:2], "D": code, "E": rule["name"], "F": ", ".join(tc_of.get(code, [])) or None,
            "G": r.get("obj") or ("NNT" if found else None), "H": period, "I": r.get("A"), "J": r.get("Av"), "K": r.get("B"), "L": r.get("Bv"),
            "M": r.get("M"), "N": r.get("thr"), "O": r["status"], "P": r["result"], "Q": r.get("label") if found else None, "R": level, "S": s, "T": point,
            "U": r.get("tax"), "V": r.get("V") if found else None, "Y": r.get("src"), "Z": r.get("ref"), "AA": r.get("missing"),
            "AB": rule["check"] if high else None, "AC": r.get("docs") if found else None, "AE": changed(code, r, level), "AF": r.get("note"),
            "AH": r.get("q") if high else None,
        }
        rows.append({**r, "code": code, "name": rule["name"], "level": level, "point": point, "check": rule["check"], "period": period})
        for col, v in vals.items():
            c = ws[f"{col}{10 + i}"]
            c.value = v
            c.font = font()
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = BORDER
            if col in ("J", "L", "M", "V") and isinstance(v, (int, float)):
                c.number_format = "#,##0"
        if level == "Cao":
            for col in "PR":
                ws[f"{col}{10 + i}"].fill = PatternFill("solid", fgColor="FCE4D6")
                ws[f"{col}{10 + i}"].font = font(True, "C00000")
        elif level == "Trung bình":
            for col in "PR":
                ws[f"{col}{10 + i}"].fill = PatternFill("solid", fgColor="FFF2CC")
                ws[f"{col}{10 + i}"].font = font(False, "B25900")
    head = {
        "A2": "3603403068", "F2": m.b.TEN, "A3": "2024-2025 (suy từ hồ sơ, chưa được chỉ định)", "F3": "B",
        "A4": "v9", "F4": "1.4", "A5": dt.date.today().strftime("%d/%m/%Y"),
        "F5": "KQ1.3 v2, KQ2.1 và KQ2.2 v2 (đã sửa). HĐ chỉ loại mã 4, 6; NCC mua vào chỉ so sheet F0. BCTC 2025 theo bản công ty ký 15/09/2026 (cán bộ chỉ định; khác quy tắc Q3, T7). K8: P03 10 triệu, P04 100 triệu (cán bộ chốt giữ 30/11/2026)",
        "A6": " | ".join(f"{s} {cnt_s[s]}" for s in (RUN, NODATA, HOLD, NOIMPL)),
        "F6": " | ".join(f"{l} {cnt_l[l]}" for l in LV),
        "A7": "Chưa tính cột W: chờ giải trình và cán bộ quyết định",
        "F7": "Dữ liệu công ty: Một phần. Tổng đề xuất truy thu: chưa có (cán bộ nhập cột AL)",
    }
    for ref, val in head.items():
        col, row = ref[0], int(ref[1:])
        start = openpyxl.utils.column_index_from_string(col)
        end = start
        for mr_ in ws.merged_cells.ranges:
            if mr_.min_row <= row <= mr_.max_row and mr_.min_col <= start <= mr_.max_col:
                end = mr_.max_col
        c = ws.cell(row, end + 1)
        if type(c).__name__ == "MergedCell":
            for mr_ in ws.merged_cells.ranges:
                if c.coordinate in mr_:
                    c = ws.cell(mr_.min_row, mr_.min_col)
        c.value = val
        c.font = font(True)
    widths = dict(A=26, B=12, C=7, D=8, E=40, F=10, G=26, H=11, I=28, J=30, K=22, L=24, M=24, N=22, O=22, P=16, Q=9, R=11, S=9, T=7, U=8,
                  V=17, W=14, X=12, Y=36, Z=34, AA=30, AB=40, AC=34, AD=14, AE=18, AF=40, AG=16, AH=40, AI=48, AJ=24, AK=18, AL=16, AM=14)
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "F10"
    ws.auto_filter.ref = "A9:AM89"

    w2 = wb["Danh_gia_28_tieu_chi_rui_ro"]
    summary = {}
    for i, tc in enumerate(tcs):
        r_ = 4 + i
        parts, levels, ran = [], [], False
        for code in tc["rules"]:
            x = R[code]
            lv = score(x, rules[code])[0]
            if x["status"] == RUN:
                ran = True
                detail = f"{x.get('A', '')}: {vn(x['Av']) if isinstance(x.get('Av'), (int, float)) and abs(x['Av']) >= 1000 else x.get('Av', '')}"
                parts.append(f"{code} {x['result']} ({detail})")
                if lv:
                    levels.append(lv)
            else:
                parts.append(f"{code} {x['status']}: {x.get('missing', '')}")
        level = max(levels, key=LV.get) if levels else ("Không phát hiện" if ran else "Chưa đánh giá")
        summary[tc["id"]] = level
        vals = [tc["id"], tc["name"], tc["cls"], tc["thr"], "; ".join(parts)[:900], level, tc["sug"] if levels else None]
        for c_, v in enumerate(vals, 1):
            c = w2.cell(r_, c_)
            c.value = v
            c.font = font()
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = BORDER
        if level in ("Cao", "Trung bình"):
            w2.cell(r_, 6).fill = PatternFill("solid", fgColor="FCE4D6" if level == "Cao" else "FFF2CC")
    for col, w in zip("ABCDEFG", (8, 52, 18, 24, 90, 16, 48)):
        w2.column_dimensions[col].width = w
    wb.save(DST3)
    return rows, cnt_s, cnt_l, summary


def table(ws, row, headers, data, widths=None, money=(), pct=()):
    for c, h in enumerate(headers, 1):
        x = ws.cell(row, c, h)
        x.font = font(True, "FFFFFF")
        x.fill = PatternFill("solid", fgColor="1F4E78")
        x.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        x.border = BORDER
    for i, line in enumerate(data, row + 1):
        for c, v in enumerate(line, 1):
            x = ws.cell(i, c, v)
            x.font = font()
            x.border = BORDER
            x.alignment = Alignment(wrap_text=isinstance(v, str), vertical="top")
            if isinstance(v, (dt.date, dt.datetime)):
                x.number_format = "dd/mm/yyyy"
            elif isinstance(v, float) and c in pct:
                x.number_format = "0.00%"
            elif isinstance(v, (int, float)) and c in money:
                x.number_format = "#,##0"
    if widths:
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    return row + len(data) + 2


def title(ws, text, note=None):
    ws["A1"] = text
    ws["A1"].font = font(True, "1F4E78", 13)
    if note:
        ws["A2"] = note
        ws["A2"].font = Font(name="Times New Roman", size=10, italic=True)


def extra_files(d, rows):
    found = sorted([r for r in rows if r["result"] == "Có phát hiện" and r["level"] != "Thông tin"], key=lambda r: (-r["point"], -(r.get("V") or 0)))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh_gia_Dau_hieu_Bat_thuong"
    title(ws, f"DẤU HIỆU BẤT THƯỜNG - {m.b.TEN} - MST 3603403068 - kỳ 2024-2025",
          "Sắp theo điểm. Là dấu hiệu cần giải trình, chưa phải kết luận vi phạm. Số tiền là cơ sở tính, không phải số thuế truy thu.")
    data = []
    for i, r in enumerate(found, 1):
        key = f"{r.get('A', '')}: {vn(r['Av']) if isinstance(r.get('Av'), (int, float)) else r.get('Av', '')}"
        if r.get("B"):
            key += f"; {r['B']}: {vn(r['Bv']) if isinstance(r.get('Bv'), (int, float)) else r.get('Bv', '')}"
        data.append([i, r["name"], r["period"], key[:700], r["level"], r.get("label"), r["point"], r.get("V"), r["check"], r.get("docs"), r["code"], r.get("note")])
    table(ws, 4, ["STT", "Dấu hiệu", "Kỳ", "Số liệu then chốt", "Mức", "Nhãn", "Điểm", "Số tiền liên quan", "Hướng kiểm tra", "Chứng từ cần xem", "Mã quy tắc", "Lưu ý"],
          data, (6, 46, 11, 56, 11, 9, 7, 18, 42, 40, 10, 44), money=(8,))
    ws.freeze_panes = "C5"
    wb.save(DSTD)

    g = openpyxl.Workbook()
    names = ["00_Tong_hop_chi_tiet", "1_NCC_F0_CanhBao", "2_NCC_DKKD_bat_thuong", "3_Ty_le_gia_von", "4_HD_ban_duoi_gia",
             "5_Khong_vay_no_EBITDA", "6_Top5_NCC", "7_Lech_HDDT_BangKe", "8_Cong_no_TK131_TK331", "9_TNCN_NLD"]
    S = {n: (g.active if i == 0 else g.create_sheet(n)) for i, n in enumerate(names)}
    S[names[0]].title = names[0]
    head = f"{m.b.TEN} - MST 3603403068 - kỳ 2024-2025"

    ws = S["00_Tong_hop_chi_tiet"]
    title(ws, f"TỔNG HỢP NỘI DUNG ĐỀ NGHỊ GIẢI TRÌNH - {head}", "Người nộp thuế điền cột Giải trình và gửi kèm chứng từ.")
    asks = [r for r in found if r.get("q")]
    table(ws, 4, ["STT", "Mã quy tắc", "Nội dung đề nghị giải trình", "Kỳ", "Số tiền liên quan", "Chứng từ đề nghị cung cấp", "Giải trình của NNT"],
          [[i, r["code"], r["q"], r["period"], r.get("V"), r.get("docs"), None] for i, r in enumerate(asks, 1)], (6, 10, 76, 11, 18, 48, 40), money=(5,))

    ws = S["1_NCC_F0_CanhBao"]
    title(ws, f"NHÀ CUNG CẤP MUA VÀO THUỘC SHEET F0 - {head}", "Danh sách mua vào chỉ so sheet F0 của sổ cảnh báo (cán bộ chốt).")
    flagged = {s["mst"] for s in d["sup"]}
    table(ws, 4, ["MST", "Tên nhà cung cấp", "Số công văn", "Giá trị mua", "Giải trình của NNT"],
          [[s["mst"], s["ten"], s["cv"], s["total"], None] for s in d["sup"]] or
          [["-", f"Không nhà cung cấp nào trong {d['n_sup']} nhà cung cấp trùng sheet F0", None, None, None]], (16, 80, 30, 20, 34), money=(4,))

    ws = S["2_NCC_DKKD_bat_thuong"]
    title(ws, f"NHÀ CUNG CẤP KHÔNG CÒN Ở TRẠNG THÁI ĐANG HOẠT ĐỘNG - {head}",
          "Danh bạ trạng thái NNT thư mục 3.2 (25/11/2026). Gồm cả trạng thái đã chấm dứt hiệu lực MST.")
    odd = sorted((x for x in d["status"].values() if x["status"] and x["status"] != "NNT đang hoạt động"), key=lambda x: -x["gt"])
    table(ws, 4, ["MST", "Tên nhà cung cấp", "Trạng thái", "Ngày đổi trạng thái", "Giá trị mua 2024-2025", "Thuế GTGT", "Số HĐ lập từ ngày đó", "Giải trình của NNT"],
          [[x["mst"], x["ten"], x["status"], x["eff"], x["gt"], x["thue"], x["n_after"], None] for x in odd], (16, 56, 52, 16, 18, 15, 14, 34), money=(5, 6, 7))

    ws = S["3_Ty_le_gia_von"]
    title(ws, f"DOANH THU - GIÁ VỐN - {head}", "BCTC 2025 dùng bản công ty ký 15/09/2026; dòng cuối là bản trong dữ liệu cơ quan thuế.")
    data = [[str(y), d["so_cai"][y]["511"]["cs"][1], d["so_cai"][y]["632"]["cs"][0], d["pl"][y]["01"], d["pl"][y]["11"], d["pl"][y]["20"],
             float(d["pl"][y]["11"] / d["pl"][y]["10"])] for y in YEARS]
    data.append(["2025 (BCTC ở CQT, 31/03/2026)", d["so_cai"][2025]["511"]["cs"][1], d["so_cai"][2025]["632"]["cs"][0], 21161811599, 20115352946, 1046458653, 20115352946 / 21161811599])
    table(ws, 4, ["Năm", "DT sổ 511", "GV sổ 632", "BCTC [01]", "BCTC [11]", "BCTC [20]", "Giá vốn / DT"], data, (30, 18, 18, 18, 18, 18, 13), money=(2, 3, 4, 5, 6), pct=(7,))

    ws = S["4_HD_ban_duoi_gia"]
    title(ws, f"HỢP ĐỒNG CÓ GIÁ VỐN KHÔNG THẤP HƠN DOANH THU, VÀ HỢP ĐỒNG CHƯA GHÉP ĐƯỢC - {head}")
    loss = [r for r in d["contracts"] if r["dt"] and r["gv"] and r["dt"] <= r["gv"]]
    nxt = table(ws, 4, ["Năm", "Hợp đồng", "Khách hàng", "Doanh thu", "Giá vốn", "Lãi gộp", "Giải trình của NNT"],
                [[r["nam"], r["ma"], r["kh"], r["dt"], r["gv"], r["dt"] - r["gv"], None] for r in loss], (8, 34, 52, 18, 18, 18, 40), money=(4, 5, 6))
    w22 = openpyxl.load_workbook(k.DST, read_only=True, data_only=True)["KQ2_511_632"]
    ws.cell(nxt, 1, "Chưa ghép được giữa sổ 511 và bảng chi phí").font = font(True, "1F4E78")
    table(ws, nxt + 1, ["Năm", "Hợp đồng", "Khách hàng", "Doanh thu", "Giá vốn", "Trạng thái", "Ghi chú"],
          [[r[0], r[1], r[2], r[3], r[4], r[6], r[8]] for r in w22.iter_rows(min_row=20, values_only=True) if r[6] and str(r[6]).startswith("KHÔNG")], money=(4, 5))

    ws = S["5_Khong_vay_no_EBITDA"]
    title(ws, f"VAY NỢ VÀ LÃI VAY - {head}", "Công ty CÓ vay ngắn hạn. Chưa tính EBITDA đầy đủ (thiếu khấu hao và mẫu sheet EBITDA).")
    table(ws, 4, ["Chỉ tiêu BCTC", "2024", "2025"],
          [[n, d[s][2024][c], d[s][2025][c]] for n, s, c in (("Vay ngắn hạn [320]", "bs", "320"), ("Vay dài hạn [338]", "bs", "338"),
           ("Chi phí tài chính [22]", "pl", "22"), ("Trong đó lãi vay [23]", "pl", "23"), ("Lợi nhuận trước thuế [50]", "pl", "50"))], (34, 20, 20), money=(2, 3))

    ws = S["6_Top5_NCC"]
    title(ws, f"5 NHÀ CUNG CẤP LỚN NHẤT - {head}", "Cơ sở: HĐĐT hợp bảng kê mua vào (KQ2.1).")
    table(ws, 4, ["Hạng", "MST", "Tên", "Giá trị chưa thuế", "Tỷ trọng", "Có trong sheet F0"],
          [[i, mst, n, v, v / d["ncc_total"], "Có" if mst in flagged else "Không"] for i, (mst, n, v) in enumerate(d["top5"], 1)], (7, 16, 62, 20, 11, 18), money=(4,), pct=(5,))

    ws = S["7_Lech_HDDT_BangKe"]
    title(ws, f"CHÊNH LỆCH TỜ KHAI - HĐĐT - BẢNG KÊ - {head}")
    data = []
    for y in YEARS:
        for q in range(1, 5):
            s = lambda rows_, col: sum(f(x[col]) for x in rows_ if int(x["Nam"]) == y and int(x["Quy"]) == q)
            t = d["tk"][(y, q)]
            a, b_, c_, e = s(d["inv"]["BAN"], "GT_chua_thue"), s(d["bk"]["BAN"], "GT_chua_thue"), s(d["inv"]["MUA"], "GT_chua_thue"), s(d["bk"]["MUA"], "GT_chua_thue")
            data.append([f"Q{q}/{y}", f(t["ct34"]), a, b_, a - f(t["ct34"]), f(t["ct23"]), c_, e, c_ - f(t["ct23"]), e - f(t["ct23"])])
    nxt = table(ws, 4, ["Quý", "TK [34]", "HĐĐT bán", "Bảng kê bán", "HĐĐT - [34]", "TK [23]", "HĐĐT mua", "Bảng kê mua", "HĐĐT - [23]", "BK - [23]"],
                data, (10,) + (18,) * 9, money=tuple(range(2, 11)))
    ws.cell(nxt, 1, "HĐ cùng số, cùng MST nhưng lệch tiền").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Số HĐ", "MST", "Tên", "Theo HĐĐT", "Theo bảng kê", "Chênh"],
                [[kk[0], kk[1], n, a, b_, a - b_] for kk, n, a, b_ in d["mism"]], money=(4, 5, 6))
    ws.cell(nxt, 1, "Dòng mua vào chỉ có trên bảng kê").font = font(True, "1F4E78")
    table(ws, nxt + 1, ["Số HĐ", "MST", "Tên", "Ngày", "Giá trị", "Thuế"],
          [[x["So_HD"], x["MST_chuan"], x["Ten_DoiTac"], x["Ngay_HD"], f(x["GT_chua_thue"]), f(x["Thue_GTGT"])] for x in d["only_bk"]], money=(5, 6))

    ws = S["8_Cong_no_TK131_TK331"]
    title(ws, f"CÔNG NỢ VÀ CHI TIỀN MẶT - {head}", "Dư ghi theo sổ cái (số thuần) và BCTC (số gộp).")
    nxt = table(ws, 4, ["Chỉ tiêu", "2024", "2025"],
                [["TK 131 dư Có thuần cuối năm (sổ)", d["so_cai"][2024]["131"]["ck"][1], d["so_cai"][2025]["131"]["ck"][1]],
                 ["Người mua trả trước BCTC [312]", d["bs"][2024]["312"], d["bs"][2025]["312"]],
                 ["TK 331 dư Có thuần cuối năm (sổ)", d["so_cai"][2024]["331"]["ck"][1], d["so_cai"][2025]["331"]["ck"][1]],
                 ["Phải trả người bán BCTC [311]", d["bs"][2024]["311"], d["bs"][2025]["311"]]], (14, 20, 24, 18, 52, 30, 36), money=(2, 3))
    ws.column_dimensions["A"].width = 36
    ws.cell(nxt, 1, "Phiếu chi tiền mặt đạt ngưỡng cần xem (mua hàng, dịch vụ, lương, lệ phí)").font = font(True, "1F4E78")
    table(ws, nxt + 1, ["Số phiếu", "Ngày", "TK đối ứng", "Số tiền", "Nội dung", "Đối tượng", "Giải trình của NNT"],
          [[c["so"], c["ngay"], c["tk"], c["tien"], c["nd"], c["doi"], None] for c in d["cash_buy"] + [x for x in d["cash"] if x["so"] in ("PC0298", "PC0190", "NVK00031")]], money=(4,))

    nxt = ws.max_row + 2
    ws.cell(nxt, 1, "Chi tiền mặt trả lại cho khách hàng (đối ứng TK 131)").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Số phiếu", "Ngày", "TK đối ứng", "Số tiền", "Nội dung", "Đối tượng", "Giải trình của NNT"],
                [[x["So_phieu_chi"], x["Ngay_CT"], x["TK_doi_ung"], f(x["So_tien"]), x["Dien_giai"], x["Ten_doi_tuong"], None] for x in d["refund_kh"]], money=(4,))
    ws.cell(nxt + 1, 1, "Người bán hoàn tiền, từ 10 triệu (ghi Có TK 331, đối ứng tiền)").font = font(True, "1F4E78")
    table(ws, nxt + 2, ["Số chứng từ", "Ngày", "TK đối ứng", "Số tiền", "Nội dung", "", "Giải trình của NNT"],
          [[t["ct"], t["gs"], t["tkdu"], t["co"], t["dg"], None, None] for t in d["refund_ncc"] if t["co"] >= 1e7], money=(4,))

    ws = S["3_Ty_le_gia_von"]
    nxt = ws.max_row + 2
    ws.cell(nxt, 1, "Hóa đơn từ 10 triệu ghi nhập kho trước ngày hóa đơn").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Chứng từ", "Số HĐ", "Ngày ghi nhập", "Ngày hóa đơn", "Người bán", "Giá trị", "Giải trình của NNT"],
                [[v[6], v[1], v[3], v[2], v[5], v[7], None] for v in d["nk"]["invs"] if "trước ngày" in v[11] and v[7] >= 1e7], money=(6,))
    grp = defaultdict(float)
    for x in d["nk"]["direct"]:
        grp[(x["ct"], x["so"], x["ngay"], x["ten"], x["tk"])] += x["gt"]
    ws.cell(nxt + 1, 1, "Mua vật tư không qua kho, từ 10 triệu").font = font(True, "1F4E78")
    table(ws, nxt + 2, ["Chứng từ", "Số HĐ", "Ngày ghi", "TK ghi Nợ", "Người bán", "Giá trị", "Giải trình của NNT"],
          [[c, so, ng, tk, ten, v, None] for (c, so, ng, ten, tk), v in sorted(grp.items(), key=lambda kv: -kv[1]) if v >= 1e7], money=(6,))

    ws = S["9_TNCN_NLD"]
    title(ws, f"THUẾ TNCN - NGƯỜI LAO ĐỘNG - {head}", "Nguồn: quyết toán 05/QTT-TNCN và phụ lục 05-1, 05-2 bản nộp sau cùng.")
    tn = d["tncn"]
    nxt = table(ws, 4, ["Năm", "Người trên 05-1", "Người trên 05-2", "Tổng thu nhập chịu thuế", "Thuế đã khấu trừ", "Phát sinh Có TK 334 (sổ)"],
                [[str(y), len(tn[y]["a"]), len(tn[y]["c"]), sum(x["tnct"] for x in tn[y]["a"] + tn[y]["c"]),
                  sum(x["thue"] for x in tn[y]["a"] + tn[y]["c"]), d["so_cai"][y]["334"]["cs"][1]] for y in YEARS], money=(4, 5, 6))
    ws.cell(nxt, 1, "Người trên phụ lục 05-2 không bị khấu trừ 10%").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Năm", "Họ và tên", "MST cá nhân", "Số CCCD", "Thu nhập chịu thuế", "Có cam kết 02/CK-TNCN? (NNT trả lời)"],
                [[str(y), x["ten"], x["mst"], x["cccd"], x["tnct"], None] for y in YEARS for x in tn[y]["c"] if not x["thue"]], money=(5,))
    ws.cell(nxt, 1, "Thông tin định danh không thống nhất").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Năm", "Họ và tên (quyết toán)", "MST", "CCCD", "Thu nhập chịu thuế", "Nội dung / Giải trình của NNT"],
                [[str(w["nam"]), w["ten"], w["mst"], w["cccd"], w["tnct"], "; ".join(w["errs"])] for w in d["parts"]["wrong"]], money=(5,))
    ws.cell(nxt, 1, "05-1 không có bảo hiểm được trừ").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Năm", "Họ và tên", "MST", "CCCD", "Thu nhập chịu thuế", "Thu nhập nơi khác"],
                [[str(x["nam"]), x["ten"], x["mst"], x["cccd"], x["tnct"], x["other"]] for x in d["parts"]["risk"] if x["bk"] == "05-1"], money=(5, 6))
    ws.cell(nxt, 1, "Tài liệu đề nghị cung cấp").font = font(True, "1F4E78")
    table(ws, nxt + 1, ["Tài liệu", "Tình trạng"], [["Cam kết 02/CK-TNCN", "Chưa nhận"], ["Tờ khai 05/KK-TNCN các quý 2024, 2025", "Chưa có"],
                                                    ["Bảng lương, hợp đồng lao động, chấm công, danh sách BHXH", "Chưa nhận"]])
    for col, w in zip("ABCDEF", (44, 30, 18, 20, 22, 36)):
        ws.column_dimensions[col].width = w
    for ws_ in g.worksheets:
        ws_.sheet_view.showGridLines = True
    g.save(DSTG)
    return len(found), len(asks)


def main():
    rules, tcs, files, order = catalog()
    d = K.collect()
    R = evaluate(d)
    missing = [c for c in order if c not in R]
    assert not missing and len(R) == 80, (missing, len(R))
    rows, cnt_s, cnt_l, summary = fill_kq3(d, R, rules, tcs, files, order)
    n_found, n_ask = extra_files(d, rows)
    print("trang thai:", dict(cnt_s))
    print("muc:", dict(cnt_l))
    tally = defaultdict(int)
    for v in summary.values():
        tally[v] += 1
    print("28 tieu chi:", dict(tally))
    print("dau hieu:", n_found, "| cau hoi giai trinh:", n_ask)
    for r in sorted([r for r in rows if r["result"] == "Có phát hiện"], key=lambda r: (-(r["point"] or 0), -(r.get("V") or 0)))[:14]:
        print("  ", r["code"], r["level"], r["point"], vn(r.get("V") or 0), "|", r["name"][:60])


if __name__ == "__main__":
    main()
