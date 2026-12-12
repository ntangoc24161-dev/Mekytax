"""Phần mở rộng của bóc tách và bản gửi, chỉ chạy khi cấu hình khai boc_tach.mo_rong = true.

Dùng cho hồ sơ không có sổ chi tiết mua hàng, doanh thu - giá vốn ghép theo chứng từ. Không có số liệu viết sẵn.
Câu hỏi gửi công ty viết trung tính, không đưa danh sách cảnh báo, mức, mã quy tắc (N10).
"""
import collections
import re
import sys
import unicodedata
from pathlib import Path

SK = Path(__file__).resolve().parents[3]
for _p in ("giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts", "phan-tich-xnt-kho/scripts", "giai-doan-3-hoan-chinh-ho-so/scripts"):
    sys.path.insert(0, str(SK / _p))
import boc_tach  # noqa: E402
import nguon as N  # noqa: E402
import quy_tac as Q  # noqa: E402
from kq2_chung import DuLieu, so  # noqa: E402

tv = N.tv
GOM, CHUA, KHAC = "Gồm thuế GTGT", "Chưa gồm thuế GTGT", "Theo chứng từ"


def thu_thap(h):
    d = DuLieu(h.path)
    o = Q.thu_thap(d, dict(P01=100, P02=1000))
    # hóa đơn đã hủy, đã bị thay thế mà vẫn trên bảng kê, kèm hóa đơn khác cùng người bán, cùng tiền
    loai = Q.TH_loai(d)
    bk = [x for x in d.bang_ke if x["chieu"] == "MUA"]
    ex = []
    for x in bk:
        if (x["so"], x["mst"], x["ngay"]) not in loai:
            continue
        tk = {l["tk"] for l in d.nkc if l["y"] == x["ngay"].year and tv.so_hd(l["ct"]) == x["so"] and l["no"] and abs(l["no"] - x["gt"]) <= 1}
        kep = [y for y in bk if y is not x and y["mst"] == x["mst"] and y["so"] != x["so"] and abs(y["gt"] - x["gt"]) <= 1000]
        ex.append(dict(x=x, tk=sorted(tk)[0] if tk else "?", kep=kep))
    o["ex"] = ex
    o["d"] = d
    return o


def so_mua_tu_nkc(h, o):
    """Thay sổ mua hàng: bút toán Nợ kho, chi phí đối ứng 331, 111, 112, ghép người bán theo số hóa đơn và tiền trên bảng kê."""
    d = o["d"]
    bk = collections.defaultdict(list)
    for x in d.bang_ke:
        if x["chieu"] == "MUA" and x["so"]:
            bk[(x["ngay"].year, x["so"], x["mst"], x["ngay"])].append(x)
    theo_so = collections.defaultdict(list)
    for (y, s, m, ngay), ds in bk.items():
        theo_so[(y, s)].append(dict(mst=m, ngay=ngay, gt=sum(v["gt"] for v in ds), thue=sum(v.get("thue") or 0 for v in ds), ten=ds[0]["ten"]))
    but = collections.defaultdict(float)
    ten_hang, tk_no, dien_giai = {}, {}, {}
    for l in d.nkc:
        if l["no"] and l["du"].startswith(("331", "111", "112")) and l["tk"][:1] in "126" and not l["tk"].startswith(("111", "112", "133", "131")):
            k = (l["y"], l["ct"], l["gs"])
            but[k] += l["no"]
            tk_no.setdefault(k, l["tk"])
            dien_giai.setdefault(k, l["dg"] or "")
            ten_hang.setdefault(k, (l["dg"] or "").split(" - ", 1)[-1].strip())
    thue_ct, ngay_ct = collections.defaultdict(float), {}
    for l in d.nkc:
        k = (l["y"], l["ct"], l["gs"])
        ngay_ct.setdefault(k, l.get("ngay") or l["gs"])
        if l["no"] and l["tk"].startswith("133"):
            thue_ct[k] += l["no"]
    ra, da, sot = [], set(), []

    def them(k, v, s, i, c):
        y, ct, gs = k
        da.add((y, s, i))
        ra.append(dict(y=y, so=ct, hd=s, mst=c["mst"], thieu_mst=not c["mst"], ncc=c["ten"], ghi=gs, ngay=c["ngay"], ten=ten_hang[k], gt=v, tk=tk_no[k]))

    for (y, ct, gs), v in sorted(but.items(), key=lambda a: (a[0][0], a[0][2], str(a[0][1]))):
        # số hóa đơn ghi trong diễn giải (phần mềm đánh số chứng từ riêng); không có thì dùng số chứng từ
        m_ = re.search(r"h(?:óa|oá) đơn(?: số)? *0*(\d+)", unicodedata.normalize("NFC", dien_giai[(y, ct, gs)]), re.I)
        so_hd = m_[1] if m_ else tv.so_hd(ct)
        ung = [(i, c) for i, c in enumerate(theo_so.get((y, so_hd), [])) if abs(c["gt"] - v) <= 1000 and (y, so_hd, i) not in da]
        if not ung:
            sot.append(((y, ct, gs), v))
            continue
        them((y, ct, gs), v, so_hd, *ung[0])
    # sổ không ghi số hóa đơn: ghép theo tiền hàng, thuế GTGT và ngày (lệch tối đa 3 ngày), làm sau khi đã ghép theo số
    for k, v in sot:
        ngay, thue = ngay_ct.get(k), thue_ct.get(k)
        if not ngay or not thue:
            continue
        ung = [(abs((ngay - c["ngay"]).days), s, i, c) for (y, s), ds in theo_so.items() if y == k[0] for i, c in enumerate(ds)
               if (y, s, i) not in da and abs(c["gt"] - v) <= 10 and abs(c["thue"] - thue) <= 10]
        ung = [u for u in ung if u[0] <= 3]
        if ung:
            _, s, i, c = min(ung, key=lambda u: u[0])
            them(k, v, s, i, c)
    ra.sort(key=lambda r: (r["y"], r["ghi"], str(r["so"])))
    h.thieu.append(f"sổ chi tiết mua hàng: người bán suy từ nhật ký chung và bảng kê, ghép được {len(ra)}/{sum(len(v) for v in theo_so.values())} hóa đơn")
    return ra


CUM = "Hóa đơn cùng ngày đạt ngưỡng, chưa có sao kê"


def so_cai(h, o):
    """Sổ kho theo từng năm. Hồ sơ sản xuất hoặc năm thiếu sổ: tỷ lệ vào giá vốn ước theo BCTC = giá vốn / (giá vốn + tồn kho cuối năm)."""
    d = o["d"]
    ra, uoc = {}, []
    for y in h.ky:
        s = dict(d.so_tk[y])
        san_xuat = h.cfg.get("tk_kho") != "156"
        if san_xuat or "156" not in s:
            gv, htk = d.bc(y, "KQKD", "11") or 0, d.bc(y, "CDKT", "140") or 0
            for tk in ("152", "154", "156"):
                s[tk] = dict(dk=(0.0, 0.0), ck=(htk, 0.0), cs=(gv + htk, gv))
            uoc.append(y)
        ra[y] = s
    if uoc:
        h.thieu.append("tỷ lệ vào giá vốn ước theo BCTC (giá vốn / (giá vốn + tồn kho cuối)) cho năm " + ", ".join(map(str, uoc)) + "; thay bằng bảng tính giá thành khi có")
    return ra


def them_dong(h, o, ra, d):
    """Nhóm khả năng cao: hóa đơn đã hủy, đã bị thay thế vẫn ghi sổ. Mỗi hóa đơn chỉ nằm một nhóm."""
    for e in o["ex"]:
        x = e["x"]
        y = x["ngay"].year
        ra = [r for r in ra if not (r["y"] == y and r["gt"] == round(x["gt"]) and (tv.so_hd(r["ct"]) == x["so"] or str(r["hd"]) == x["so"]))]
        mc, kieu = boc_tach.muc_tk(e["tk"], h.cfg.get("che_do", "TT200"))
        ghi = "Hóa đơn đã hủy hoặc đã bị thay thế trên hệ thống hóa đơn điện tử. Cần: hóa đơn thay thế, biên bản hủy, phiếu nhập kho, chứng từ thanh toán"
        if e["kep"]:
            ghi += ". Bảng kê còn có hóa đơn " + ", ".join(f"{v['so']} ngày {v['ngay']:%d/%m/%Y}" for v in e["kep"]) + " cùng người bán, cùng tiền"
        ra.append(dict(muc=boc_tach.CAO, nhom="Hóa đơn đã hủy, đã bị thay thế vẫn kê khai và ghi sổ", y=y, ct=x["so"], hd=x["so"], mst=x["mst"], ten=x["ten"], tk=e["tk"],
                       mc=mc, kieu=kieu, gt=round(x["gt"]), ghi=ghi, ngay=x["ngay"], noidung=f"Thuế GTGT {x['thue']:,.0f}".replace(",", ".")))
    # cụm cùng ngày: lập lại theo từng hóa đơn, vì số chứng từ có thể trùng giữa các người bán
    ra = [r for r in ra if r["nhom"] != CUM]
    cum = {(c["mst"], c["ngay"]) for c in d["cum"]}
    da = {(r["y"], str(r["hd"]), r["gt"]) for r in ra}
    for x in d["so_mua"]:
        if (x["mst"], x["ngay"]) not in cum or (x["y"], x["hd"], round(x["gt"])) in da:
            continue
        mc, kieu = boc_tach.muc_tk(x["tk"], h.cfg.get("che_do", "TT200"))
        ra.append(dict(muc=boc_tach.CHO, nhom=CUM, y=x["y"], ct=x["so"], hd=x["hd"], mst=x["mst"], ten=x["ncc"], tk=x["tk"], mc=mc, kieu=kieu, gt=round(x["gt"]),
                       ghi="Chỉ là rủi ro nếu không thanh toán qua ngân hàng. Cần: sao kê, ủy nhiệm chi", ngay=x["ngay"], noidung=x["ten"]))
    ra.sort(key=lambda r: (boc_tach.MUC.index(r["muc"]), r["nhom"], r["y"], str(r["ct"]), r["tk"]))
    return ra


def them_doanh_thu(h, o, dt_rows):
    for y in h.ky:
        ds = [s for s in o["lo"] if s["y"] == y]
        if ds:
            dt_rows.append((boc_tach.GT, "Chứng từ bán có giá vốn không thấp hơn doanh thu", y, round(sum(s["gv"] - s["dt"] for s in ds)),
                            f"{len(ds)} chứng từ. Giá vốn trừ doanh thu, chưa bù chứng từ có lãi. Cần: phiếu xuất kho, đơn giá xuất, bảng giá bán"))
    return dt_rows


def cau_hoi(h, o):
    d = o["d"]
    ky = h.ky
    ra = []

    def them(nhom, noi_dung, so_tien, cach_hieu, chung_tu, *bang):
        bang = [b for b in bang if b and b[1]]
        if bang:
            ra.append(dict(nhom=nhom, noi_dung=noi_dung, so_tien=so_tien, cach_hieu=cach_hieu, chung_tu=chung_tu, bang=bang))

    dong = []
    for e in o["ex"]:
        x = e["x"]
        dong.append((x["so"], x["ngay"], x["mst_hien"], x["ten"], x["gt"], x["thue"],
                     "Đã hủy hoặc đã bị thay thế; bảng kê còn có số " + ", ".join(v["so"] for v in e["kep"]) + " cùng tiền" if e["kep"] else "Đã hủy hoặc đã bị thay thế"))
    them("A", "Giải trình hóa đơn mua đã hủy hoặc đã bị thay thế nhưng vẫn kê khai khấu trừ và ghi sổ", sum(e["x"]["gt"] for e in o["ex"]), CHUA,
         "Hóa đơn gốc, hóa đơn thay thế, biên bản hủy, phiếu nhập kho, chứng từ thanh toán, tờ khai bổ sung nếu đã điều chỉnh",
         (("Số hóa đơn", "Ngày", "MST người bán", "Tên người bán", "Giá trị", "Thuế GTGT", "Tình trạng"), dong, (4, 5), None))
    g = sorted(o["ghep_MUA"]["chi_hddt"], key=lambda x: (x["ngay"], x["so"]))
    them("A", "Giải trình hóa đơn mua có trên hóa đơn điện tử nhưng chưa thấy trên bảng kê mua vào: lý do, có ghi vào chi phí hay không", sum(x["gt"] for x in g), CHUA,
         "Hóa đơn, chứng từ hạch toán, chứng từ thanh toán",
         (("Số hóa đơn", "Ngày", "MST người bán", "Tên người bán", "Giá trị"), [(x["so"], x["ngay"], x["mst_hien"], x["ten"], x["gt"]) for x in g], (4,), None))
    trong = [x for x in d.bang_ke if x["chieu"] == "BAN" and not x["mst"]]
    them("A", "Bổ sung mã số thuế người mua cho các dòng bảng kê bán ra để trống", sum(x["gt"] for x in trong), CHUA, "Hóa đơn bán ra",
         (("Số hóa đơn", "Ngày", "Tên người mua", "Giá trị"), [(x["so"], x["ngay"], x["ten"], x["gt"]) for x in trong], (3,), None))
    ch = []
    for y in ky:
        x = d.to_khai_gtgt.get((y, 4))
        v = d.bc(y, "CDKT", "181")
        if x and v is not None and abs(v - so(x.get("ct43"))) > 100:
            ch.append((y, v, so(x.get("ct43")), v - so(x.get("ct43"))))
    them("A", "Giải trình chênh lệch giữa thuế GTGT được khấu trừ trên báo cáo tài chính và chỉ tiêu [43] tờ khai quý 4", sum(abs(r[3]) for r in ch), "Số thuế",
         "Sổ cái TK 133, bảng đối chiếu", (("Năm", "Báo cáo tài chính", "Tờ khai quý 4, [43]", "Chênh lệch"), ch, (), None))

    them("B", "Giải trình các trường hợp doanh thu ghi sổ trước ngày lập hóa đơn: ngày giao hàng, thời điểm lập hóa đơn", sum(s["dt"] for s, _ in o["som"]), CHUA,
         "Phiếu xuất kho, biên bản giao hàng, hợp đồng",
         (("Chứng từ", "Ngày ghi sổ", "Ngày hóa đơn", "Người mua", "Doanh thu"), [(s["ct"], s["ngay"], x["ngay"], x["ten"], s["dt"]) for s, x in o["som"]], (4,), None))
    mua = {x["mst"]: x["ten"] for x in d.hddt if x["chieu"] == "MUA" and x["mst"]}
    hai = [m for m in sorted({x["mst"] for x in d.hddt if x["chieu"] == "BAN"} & set(mua))]
    dong = [(m, mua[m], round(sum(x["gt"] for x in d.hddt if x["mst"] == m and x["chieu"] == "MUA")), round(sum(x["gt"] for x in d.hddt if x["mst"] == m and x["chieu"] == "BAN"))) for m in hai]
    them("B", "Giải trình giao dịch vừa mua vừa bán với cùng một đối tác", None, KHAC, "Hợp đồng hai chiều, biên bản bù trừ công nợ, giao nhận, thanh toán",
         (("MST", "Tên đối tác", "Mua của đối tác", "Bán cho đối tác"), dong, (2, 3), None))

    lo = sorted(o["lo"], key=lambda s: (s["y"], s["ngay"]))
    them("C", "Giải trình các chứng từ bán có giá vốn không thấp hơn doanh thu; phương pháp tính giá xuất kho", sum(s["gv"] - s["dt"] for s in lo),
         "Giá vốn trừ doanh thu", "Phiếu xuất kho (số lượng, đơn giá), bảng tính giá xuất kho, hợp đồng bán",
         (("Chứng từ", "Ngày", "Mặt hàng", "Doanh thu", "Giá vốn"), [(s["ct"], s["ngay"], "; ".join(s["mh"])[:100], round(s["dt"]), round(s["gv"])) for s in lo], (3, 4), None))
    ton = sorted((x for x in o["ton"]["ds"] if x["nhom"]), key=lambda x: -x["ckt"]) if o["ton"] else []
    them("C", "Giải trình hàng tồn kho lâu không xuất bán: tình trạng, nơi để, kết quả kiểm kê", sum(x["ckt"] for x in ton), "Giá trị tồn cuối kỳ",
         "Biên bản kiểm kê, phiếu nhập, hóa đơn mua lô hàng",
         (("Mã hàng", "Tên hàng", "ĐVT", f"SL tồn cuối {ky[-1]}", "Giá trị tồn"), [(x["ma"], x["ten"], x["dvt"], round(x["ck"], 2), round(x["ckt"])) for x in ton], (4,), None))

    sc = []
    for y in ky:
        vay = d.bc(y, "CDKT", "316") or 0
        tien = round(sum(l["no"] - l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("111")))
        sc.append((y, d.bc(y, "CDKT", "110"), vay, d.bc(y, "KQKD", "22"), tien))
    if any(r[2] and (r[1] or 0) > 1_000_000_000 for r in sc):
        them("D", "Giải trình số dư tiền mặt lớn trong khi công ty đang vay; cung cấp biên bản kiểm quỹ cuối năm", None, KHAC,
             "Biên bản kiểm quỹ, sổ quỹ, hợp đồng vay, chứng từ nhận và trả nợ",
             (("Năm", "Tiền trên báo cáo tài chính", "Vay trên báo cáo tài chính", "Chi phí tài chính", "Tiền mặt tăng giảm trong năm"), sc, (), None))
    g = sorted(o["ghep_BAN"]["chi_hddt"], key=lambda x: (x["ngay"], x["so"]))
    them("A", "Giải trình hóa đơn bán ra có trên hóa đơn điện tử nhưng chưa thấy trên bảng kê bán ra: đã kê khai, ghi doanh thu hay chưa", sum(x["gt"] for x in g), CHUA,
         "Hóa đơn, biên bản hủy hoặc thay thế, chứng từ ghi doanh thu, tờ khai bổ sung nếu có",
         (("Số hóa đơn", "Ngày", "MST người mua", "Tên người mua", "Giá trị"), [(x["so"], x["ngay"], x["mst_hien"], x["ten"], x["gt"]) for x in g], (4,), None))
    if o["gop"]:
        them("C", "Cung cấp bảng tính giá thành và chi tiết giá vốn theo từng hóa đơn bán đối với giá vốn kết chuyển một lần cuối năm", sum(o["gop"].values()), CHUA,
             "Bảng tính giá thành, định mức, phiếu nhập kho thành phẩm, phiếu xuất kho",
             (("Năm", "Giá vốn kết chuyển cuối năm"), sorted((y, round(v)) for y, v in o["gop"].items()), (1,), None))
    gv = []
    for y in ky:
        so_ = round(sum(l["no"] for l in d.nkc if l["y"] == y and l["tk"].startswith("632") and not l["du"].startswith("911")))
        bc = d.bc(y, "KQKD", "11")
        # Năm không đọc được sổ là thiếu nguồn, không phải giá vốn bằng 0.
        if y in d.nam_nkc and bc is not None and abs(so_ - bc) > 1_000_000:
            gv.append((y, so_, bc, round(so_ - bc)))
    them("C", "Giải trình chênh lệch giá vốn giữa sổ kế toán và báo cáo tài chính đã nộp", sum(abs(r[3]) for r in gv), "Chênh lệch tuyệt đối",
         "Sổ cái TK 632, bút toán điều chỉnh, báo cáo tài chính", (("Năm", "Sổ kế toán", "Báo cáo tài chính", "Chênh lệch"), gv, (), None))
    ton_bc = []
    for y in ky:
        s = d.so_tk[y]
        if all(t in s for t in ("152", "154", "155")):
            v = sum(s[t]["ck"][0] - s[t]["ck"][1] for t in ("152", "154", "155", "156") if t in s)
            bc = d.bc(y, "CDKT", "140")
            if bc is not None and abs(v - bc) > 1_000_000:
                ton_bc.append((y, round(v), bc, round(v - bc)))
    them("C", "Giải trình chênh lệch hàng tồn kho giữa sổ chi tiết và báo cáo tài chính", sum(abs(r[3]) for r in ton_bc), "Chênh lệch tuyệt đối",
         "Biên bản kiểm kê, sổ chi tiết kho, báo cáo nhập xuất tồn", (("Năm", "Sổ chi tiết (152, 154, 155, 156)", "Báo cáo tài chính", "Chênh lệch"), ton_bc, (), None))
    lg = []
    for y in ky:
        k = d.to_khai_nam.get(("953", y))
        if not k:
            continue
        m = {e.tag.split("}")[-1]: e.text for e in next(e for e in k[1].iter() if e.tag.split("}")[-1] == "CTieuTKhaiChinh").iter()}
        so_ = round(sum(l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("334")))
        if so_ and abs(so_ - so(m.get("ct23"))) > 50_000_000:
            lg.append((y, so_, so(m.get("ct23")), round(so_ - so(m.get("ct23")))))
    them("E", "Giải trình chênh lệch giữa tiền lương hạch toán và thu nhập chịu thuế trên quyết toán thuế TNCN", sum(abs(r[3]) for r in lg), "Chênh lệch tuyệt đối",
         "Bảng lương, hợp đồng lao động, chứng từ chi, danh sách đóng bảo hiểm, bảng đối chiếu",
         (("Năm", "Phát sinh Có TK 334", "Thu nhập chịu thuế trên quyết toán", "Chênh lệch"), lg, (), None))
    luong = {y: round(sum(l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("334"))) for y in ky}
    if not any(luong.values()):
        them("E", "Trình bày bộ máy thực hiện mua bán, giao nhận, kế toán khi sổ sách không phát sinh tiền lương", None, KHAC,
             "Hợp đồng lao động hoặc dịch vụ thuê ngoài, danh sách đóng bảo hiểm, tờ khai thuế TNCN các quý, chứng từ chi trả",
             (("Năm", "Doanh thu", "Phát sinh tiền lương TK 334"), [(y, d.bc(y, "KQKD", "01"), luong[y]) for y in ky], (), None))
    return ra
