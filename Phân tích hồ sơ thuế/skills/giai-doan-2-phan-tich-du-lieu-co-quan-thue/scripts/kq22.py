"""KQ2.2: doanh thu - giá vốn theo chứng từ, kho, công nợ, tiền mặt, cụm hóa đơn."""
import collections
import re
import sys
import unicodedata
from copy import copy
from pathlib import Path

import kq2_them
sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "phan-tich-xnt-kho" / "scripts"))
import ton_kho_lau
from kq2_chung import MONEY, NA, N, dau_trang, ghi_chu, hang, mo_mau, put, thay_vung, tieu_de, tv, xoa_tu


def ten_gon(s):
    """Rút gọn tên đơn vị để ghép tên trên sổ (viết tắt) với tên trên hóa đơn."""
    s = unicodedata.normalize("NFC", str(s or "")).upper()
    for a, b in (("TRÁCH NHIỆM HỮU HẠN", "TNHH"), ("MỘT THÀNH VIÊN", "MTV"), ("SẢN XUẤT", "SX"), ("THƯƠNG MẠI", "TM"), ("DỊCH VỤ", "DV"),
                 ("CỔ PHẦN", "CP"), ("CHI NHÁNH", "CN"), ("&", " "), ("OÀ", "ÒA"), ("OÁ", "ÓA"), ("UỶ", "ỦY")):
        s = s.replace(a, b)
    return re.sub(r"^\W*(CÔNG TY|CTY|CT)(?!\w)", "", s).strip()


def sheet_511(ws, d):
    hd = collections.defaultdict(set)
    for x in d.hddt:
        if x["chieu"] == "BAN":
            hd[(x["ngay"], x["so"])].add(x["ten"])
    g = {}
    for l in d.nkc:
        tk = l["tk"]
        if not tk.startswith(("511", "632")) or l["du"].startswith("911"):  # bỏ kết chuyển
            continue
        k = (l["y"], l["gs"], l["ct"])
        s = g.setdefault(k, dict(dt=0.0, gv=0.0, dg=[]))
        if tk.startswith("511"):
            s["dt"] += l["co"] - l["no"]
        else:
            s["gv"] += l["no"] - l["co"]
        ten = l["dg"].split(" - ", 1)[-1].strip()
        if ten and ten not in s["dg"]:
            s["dg"].append(ten)
    dong = sorted(g.items(), key=lambda kv: (kv[0][0], kv[0][1], str(kv[0][2])))
    tong = {y: [sum(s["dt"] for k, s in dong if k[0] == y), sum(s["gv"] for k, s in dong if k[0] == y)] for y in d.ky}

    dau, cuoi = 21, 20 + len(dong)
    ws["A19"].value = "II. BẢNG CHI TIẾT ĐỐI CHIẾU THEO CHỨNG TỪ BÁN HÀNG (nhật ký chung; doanh thu và giá vốn cùng ngày, cùng số chứng từ)"
    ws["B20"].value, ws["E20"].value = "Chứng từ", "Giá vốn TK 632"
    ws["J20"].value, ws["J20"]._style = "Mặt hàng", copy(ws["I20"]._style)
    kieu = [copy(ws.cell(21, c)._style) for c in range(1, 10)]
    duoi = collections.defaultdict(lambda: [0, 0.0, 0.0])
    khong = collections.Counter()
    for i, ((y, ngay, ct), s) in enumerate(dong):
        r = dau + i
        for c in range(1, 10):
            ws.cell(r, c)._style = copy(kieu[c - 1])
        co_dt, co_gv = round(s["dt"]) != 0, round(s["gv"]) != 0
        tt = "KHỚP_CT" if co_dt and co_gv else "KHÔNG_CÓ_632" if co_dt else "KHÔNG_CÓ_511"
        khong[(y, tt)] += 1
        if tt == "KHỚP_CT" and s["dt"] - s["gv"] <= 0:
            duoi[y][0] += 1
            duoi[y][1] += s["dt"]
            duoi[y][2] += s["gv"]
        kh = "; ".join(sorted(hd.get((ngay, tv.so_hd(ct)), ())))
        hang(ws, r, [y, f"{ct} ngày {ngay:%d/%m/%Y}", kh or None, round(s["dt"]) if co_dt else "", round(s["gv"]) if co_gv else ""], dang={"A": "0"})
        ws[f"F{r}"] = f'=IF(COUNT(D{r},E{r})<2,"",D{r}-E{r})'
        ws[f"F{r}"].number_format = MONEY
        put(ws, f"G{r}", tt)
        ws[f"H{r}"] = f'=IF(COUNTA(A{r}:C{r})=0,"",IF(F{r}="","Chưa đủ nguồn",IF(F{r}<=0,"Có","Không")))'
        put(ws, f"I{r}", None if kh else "Không thấy HĐĐT bán cùng ngày, cùng số")
        put(ws, f"J{r}", "; ".join(s["dg"])[:120])

    for r in range(5, 18):
        for col in "BCDEFG":
            ws[f"{col}{r}"].value = None
    put(ws, "B5", "Tổng cộng (kỳ kiểm tra)")
    rng = lambda c: f"${c}${dau}:${c}${cuoi}"
    for col, y in zip("CD", d.ky):
        put(ws, f"{col}5", y, "0")
        put(ws, f"{col}6", round(tong[y][0]))
        put(ws, f"{col}7", round(tong[y][1]))
        put(ws, f"{col}8", f"={col}6-{col}7", MONEY)
        put(ws, f"{col}9", f'=IF({col}6=0,"",{col}8/{col}6)', "0.00%")
        put(ws, f"{col}13", f'=COUNTIFS({rng("A")},{col}$5,{rng("G")},"KHÔNG_CÓ_632")', "0")
        put(ws, f"{col}14", f'=COUNTIFS({rng("A")},{col}$5,{rng("G")},"KHÔNG_CÓ_511")', "0")
        put(ws, f"{col}15", f'=COUNTIFS({rng("A")},{col}$5,{rng("G")},"KHỚP_CT",{rng("H")},"Có")', "0")
        put(ws, f"{col}16", f'=IF({col}6=0,"",SUMIFS({rng("D")},{rng("A")},{col}$5,{rng("G")},"KHỚP_CT",{rng("H")},"Có")/{col}6)', "0.00%")
    for r in (6, 7, 8, 13, 14, 15):
        put(ws, f"B{r}", f"=SUM(C{r}:D{r})", MONEY if r < 13 else "0")
    put(ws, "B9", '=IF(B6=0,"",B8/B6)', "0.00%")
    ghi_chu(ws, "A17", "Dòng 10-12 để trống: sổ không tách mặt hàng đủ để ghép từng dòng; đã ghép theo chứng từ (bảng II).")
    for col, w in zip("BCDEFGHIJ", (28, 44, 18, 18, 18, 18, 22, 36, 50)):
        ws.column_dimensions[col].width = max(w, 16)
    return dict(dau=dau, cuoi=cuoi, n=len(dong), tong=tong, duoi=dict(duoi), khong=khong)


def kho_gia_thanh(wb, d):
    ws, wg = wb["KQ2_Kho_Gia_thanh"], wb["KQ2_Gia_thanh_va_Dinh_muc"]
    tk = d.h.cfg.get("tk_kho", "152")
    thuong_mai = tk == "156"
    sc = d.h.so_cai()
    if thuong_mai:
        ws["A5"].value = "PHẦN 1. NHẬP – XUẤT – TỒN KHO HÀNG HÓA (TK 156)"
        ws["B33"].value = "Tồn kho hàng hóa TK 156 (CK, thành tiền)"
    kq = {}
    for i, y in enumerate(d.ky):
        p = d.h.tep("ton_kho", y)
        r, r3 = 7 + i, 34 + i
        put(ws, f"A{r}", y, "0")
        put(ws, f"A{r3}", y, "0")
        tong = None
        if p:
            _, tong = tv.doc_ton_kho(p)
        if tong:
            for col, v in zip("BCDEFGHI", tong):
                put(ws, f"{col}{r}", v, MONEY if col in "CEGI" else "#,##0.00")
            ws[f"J{r}"] = f'=IF(COUNT(B{r},D{r},F{r},H{r})<4,"",ROUND(B{r}+D{r}-F{r}-H{r},3))'
            put(ws, f"L{r}", "Dòng tổng báo cáo tồn kho (số lượng cộng nhiều đơn vị tính)")
        else:
            put(ws, f"L{r}", NA)
        so_kho = sc[y].get(tk, {}).get("ck")
        htk = d.bc(y, "CDKT", "140")
        if so_kho:
            put(ws, f"B{r3}", so_kho[0] - so_kho[1])
        put(ws, f"C{r3}", 0)
        put(ws, f"K{r3}", 0)
        if htk is not None:
            put(ws, f"E{r3}", htk)
        dt10 = d.bc(y, "KQKD", "10")
        if dt10 is not None:
            put(ws, f"G{r3}", dt10)
        put(ws, f"J{r3}", f"Sổ chi tiết TK {tk}" if so_kho else NA)
        kq[y] = dict(xnt=tong, so=so_kho, htk=htk, dt=dt10)

        gv = round(sum(l["no"] for l in d.nkc if l["y"] == y and l["tk"].startswith("632") and not l["du"].startswith("911")))
        r2 = 21 + i
        put(wg, f"A{r2}", y, "0")
        put(wg, f"A{7 + i}", y, "0")
        if thuong_mai:
            put(wg, f"K{7 + i}", "Doanh nghiệp thương mại: không tập hợp 621, 622, 627, 154")
        put(wg, f"B{r2}", gv)
        for col, ma in (("C", "11"), ("E", "10"), ("F", "20")):
            v = d.bc(y, "KQKD", ma)
            if v is not None:
                put(wg, f"{col}{r2}", v)
        put(wg, f"J{r2}", "Cột B: phát sinh Nợ TK 632 trên nhật ký chung. BCTC lấy mã 11, 10, 20.")
        kq[y].update(gv=gv, gv_bc=d.bc(y, "KQKD", "11"))
    ws.column_dimensions["L"].width = ws.column_dimensions["J"].width = 55

    w = wb["KQ2_NhapKho_HoaDon"]
    xoa_tu(w, 5)
    tieu_de(w, 4, None)
    tieu_de(w, 4, "A. Tổng hợp theo năm", ["Năm", "Chỉ tiêu", "Nhập kho theo XNT", f"Phát sinh Nợ TK {tk}", "Chênh XNT - sổ", "Ghi chú"])
    for i, y in enumerate(d.ky):
        r = 6 + i
        cs = sc[y].get(tk, {}).get("cs")
        nhap = kq[y]["xnt"][3] if kq[y]["xnt"] else None
        kq[y].update(nhap=nhap, no_kho=cs[0] if cs else None)
        hang(w, r, [y, "Hàng nhập trong năm", nhap, cs[0] if cs else None], dang={"A": "0"})
        if nhap is not None and cs:
            put(w, f"E{r}", f"=C{r}-D{r}", MONEY)
    for r, t in ((9, "B. Mua vật tư ghi thẳng chi phí, giá vốn"), (11, "C. Hóa đơn trên sổ mua hàng cần xem"), (13, "D. Đơn giá cùng mặt hàng chênh lớn")):
        tieu_de(w, r, t)
        put(w, f"A{r + 1}", "Chưa đủ nguồn: công ty chưa cung cấp sổ chi tiết mua hàng (có hóa đơn, người bán, mã hàng).")
    return kq


def cong_no_tien_mat(wb, d):
    ws = wb["KQ2_Cong_no_Tien_mat"]
    cn = {(tk, y): d.cong_no(tk, y) for tk in ("131", "331") for y in d.ky}
    for i, y in enumerate(d.ky):
        r = 8 + i
        put(ws, f"A{r}", y, "0")
        a, b = cn[("131", y)], cn[("331", y)]
        if a:
            t = a[1]
            for col, v in (("B", t[0] - t[1]), ("C", t[2]), ("D", t[3])):
                put(ws, f"{col}{r}", v)
        if b:
            t = b[1]
            for col, v in (("F", t[1] - t[0]), ("G", t[3]), ("H", t[2]), ("M", sum(x["so"][5] for x in b[0]))):
                put(ws, f"{col}{r}", v)
        dt10 = d.bc(y, "KQKD", "10")
        if dt10 is not None:
            put(ws, f"K{r}", dt10)
    ghi_chu(ws, "A18", "Số dư 131, 331 ghi số thuần theo bảng tổng hợp công nợ; cột M là dư Có gộp TK 331.")

    # ngân hàng: lấy tên sổ phụ, không có sao kê
    put(ws, "B21", "Chưa có sao kê ngân hàng")
    put(ws, "G21", "Chưa nạp")
    put(ws, "H21", "Cần sao kê có xác nhận và ủy nhiệm chi cả kỳ")

    chi = sorted(N.chi_tien_mat(d.nkc, d.h.tc), key=lambda p: (p["ngay"], str(p["ct"])))
    p10, p11, p12 = ws["B31"].value, ws["D31"].value, ws["F31"].value
    nguong_cfg = dict((a, b) for a, b in d.h.tc.get("nguong_tien_mat", []))
    if p10 != 20_000_000 or (nguong_cfg and p11 != list(nguong_cfg.values())[0]):
        d.ghi_chu.append("Ngưỡng tiền mặt trên mẫu khác cấu hình hồ sơ")
    bk = collections.defaultdict(list)
    for x in d.bang_ke:
        if x["chieu"] == "MUA" and x["mst"]:
            bk[(x["ngay"], x["mst"])].append(x)
    hoa_don = [dict(x) for ds in bk.values() for x in tv.gop_theo_hoa_don([dict(v) for v in ds])]
    cum = N.cum_cung_ngay(hoa_don, d.h.tc)
    ten = {x["mst"]: (x["mst_hien"], x["ten"]) for x in d.bang_ke}

    them = max(0, len(chi) - 15)
    if them:
        ws.move_range("A50:L66", rows=them, translate=True)
        for r in range(49, 34 + len(chi)):
            for c in range(1, 13):
                ws.cell(r, c)._style = copy(ws.cell(34, c)._style)
    cuoi_a = 34 + max(len(chi), 15) - 1
    for i, p in enumerate(chi):
        r = 34 + i
        hang(ws, r, [p["ct"], p["ngay"], ", ".join(sorted(p["du"])), round(p["tong"]), p["nd"]], dang={"A": "@"})
        put(ws, f"J{r}", "Không")
        put(ws, f"L{r}", f"Chi bằng tiền mặt theo nhật ký chung; trong đó thuế GTGT {p['thue']:,.0f}".replace(",", "."))
        ws[f"H{r}"] = f'=IF(B{r}="","",IF(B{r}>=$F$31,$D$31,$B$31))'
        ws[f"H{r}"].number_format = MONEY
        ws[f"K{r}"] = (f'=IF(COUNTA(A{r}:G{r})=0,"",IF(OR(D{r}="",H{r}=""),"Chưa đủ nguồn",'
                       f'IF(D{r}>=H{r},"Vượt ngưỡng","Không vượt")))')
    dau_b = 52 + them
    cuoi_b = dau_b + max(len(cum), 15) - 1
    for r in range(dau_b + 15, cuoi_b + 1):
        for c in range(1, 13):
            ws.cell(r, c)._style = copy(ws.cell(dau_b, c)._style)
    for i, c in enumerate(cum):
        r = dau_b + i
        m, t = ten.get(c["mst"], (c["mst"], ""))
        hang(ws, r, [i + 1, c["ngay"], m, t, c["n"], round(c["gt"]), round(c["thue"])], dang={"A": "0", "C": "@", "E": "0"})
        ws[f"H{r}"] = f'=IF(COUNT(F{r},G{r})<2,"",F{r}+G{r})'
        ws[f"H{r}"].number_format = MONEY
        put(ws, f"I{r}", "Chưa đối chiếu")
        ws[f"J{r}"] = (f'=IF(COUNTA(A{r}:G{r})=0,"",IF(OR(B{r}="",H{r}=""),"Chưa đủ nguồn",'
                       f'IF(H{r}>=IF(B{r}>=$F$31,$D$31,$B$31),"Vượt ngưỡng","Không vượt")))')
        put(ws, f"K{r}", "Gộp từ bảng kê mua vào; chưa đối chiếu chứng từ thanh toán")

    kq = cong_no_doi_tuong(wb["KQ2_CongNo_DoiTuong"], d, cn)
    kq.update(chi=chi, cum=cum, cuoi_a=cuoi_a, dau_b=dau_b, cuoi_b=cuoi_b, cn=cn)
    return kq


def cong_no_doi_tuong(ws, d, cn):
    xoa_tu(ws, 4)
    r = 4
    tieu_de(ws, r, "A. Số dư cuối năm: tổng hợp công nợ so BCTC ở cơ quan thuế",
            ["Năm", "Chỉ tiêu", "Mã BCTC", "Tổng hợp công nợ", "BCTC công ty", "Chênh", "BCTC ở cơ quan thuế", "Chênh"])
    r += 2
    chenh = []
    for y in d.ky:
        for tk, cot, ten, ma in (("131", 4, "Phải thu khách hàng (dư Nợ 131)", "131"), ("131", 5, "Người mua trả trước (dư Có 131)", "312"),
                                 ("331", 4, "Trả trước người bán (dư Nợ 331)", "132"), ("331", 5, "Phải trả người bán (dư Có 331)", "311")):
            if not cn[(tk, y)]:
                continue
            v = round(sum(x["so"][cot] for x in cn[(tk, y)][0]))
            b = d.bc(y, "CDKT", ma)
            hang(ws, r, [y, ten, ma, v, "Chưa có", None, b], dang={"A": "0", "C": "@"})
            if b is not None:
                put(ws, f"H{r}", f"=D{r}-G{r}", MONEY)
                if abs(v - b) > 5:
                    chenh.append((y, ten, v, b))
            r += 1
    kq = dict(chenh=chenh, lech={})
    for tk, chu, chieu, i_ps, cot_k in (("131", "B. Phải thu khách hàng - TK 131", "BAN", 2, "PS Nợ - HĐĐT"),
                                        ("331", "C. Phải trả người bán - TK 331", "MUA", 3, "PS Có - HĐĐT")):
        r += 2
        tieu_de(ws, r, chu, ["Năm", "Mã đối tượng", "Tên đối tượng", "Dư Nợ đầu năm", "Dư Có đầu năm", "Phát sinh Nợ", "Phát sinh Có",
                             "Dư Nợ cuối năm", "Dư Có cuối năm", "HĐĐT trong năm (gồm thuế)", cot_k, "Dấu hiệu"])
        r += 2
        lech = []
        for y in d.ky:
            if not cn[(tk, y)]:
                continue
            cua_nam = [dict(x, ten=ten_gon(x["ten"])) for x in d.hddt if x["chieu"] == chieu and x["nam"] == y]
            hd = collections.defaultdict(float)
            for x in cua_nam:
                hd[x["mst"]] += x["tt"]
            da = set()
            for x in sorted(cn[(tk, y)][0], key=lambda v: -v["so"][i_ps]):
                # mã nội bộ: ghép theo bí danh, MST, tên, đuôi MST (D07); mỗi MST chỉ tính một lần
                khop = {v["mst"] for v in tv.ghep_doi_tuong(x["ma"], ten_gon(x["ten"]), cua_nam, d.h.cfg.get("bi_danh"))}
                co = bool(khop - da)
                v = round(sum(hd[m] for m in khop - da))
                da |= khop
                chenh_hd = round(x["so"][i_ps]) - v
                dau = []
                if abs(chenh_hd) > 1000:
                    dau.append("Lệch với HĐĐT" if co else "Không thấy HĐĐT theo MST hoặc tên")
                    lech.append((y, x["ma"], x["ten"], chenh_hd))
                if tk == "131" and x["so"][5] > 0:
                    dau.append("Dư Có cuối năm (người mua trả trước)")
                if tk == "331" and x["so"][4] > 0:
                    dau.append("Dư Nợ cuối năm (trả trước người bán)")
                hang(ws, r, [y, x["ma"], x["ten"]] + [round(v2) for v2 in x["so"]] + [v, chenh_hd, "; ".join(dau)], dang={"A": "0", "B": "@"})
                r += 1
            for m in sorted(set(hd) - da):
                t = next(v["ten"] for v in d.hddt if v["mst"] == m and v["chieu"] == chieu)
                hang(ws, r, [y, m, t, 0, 0, 0, 0, 0, 0, round(hd[m]), -round(hd[m]), "Có HĐĐT nhưng không có trên bảng công nợ"], dang={"A": "0", "B": "@"})
                lech.append((y, m, t, -round(hd[m])))
                r += 1
        kq["lech"][tk] = lech
    for khoa, chu, loc in (("chi_131", "D. Chi tiền đối ứng TK 131 (trả lại khách hàng)", lambda l: l["tk"].startswith(("111", "112")) and l["co"] and l["du"].startswith("131")),
                           ("thu_331", "E. Thu tiền đối ứng Có TK 331 (người bán trả lại)", lambda l: l["tk"].startswith(("111", "112")) and l["no"] and l["du"].startswith("331"))):
        r += 2
        tieu_de(ws, r, chu, ["Số chứng từ", "Ngày", "Số tiền", "Nội dung trên sổ", "Đối tượng", "Giải trình của NNT"])
        r += 2
        ds = sorted((l for l in d.nkc if loc(l)), key=lambda l: l["gs"])
        for l in ds:
            hang(ws, r, [l["ct"], l["gs"], round(l["co"] or l["no"]), l["dg"]], dang={"A": "@"})
            r += 1
        if not ds:
            put(ws, f"A{r}", "Không phát sinh trên nhật ký chung")
            r += 1
        kq[khoa] = (len(ds), sum(l["co"] or l["no"] for l in ds))
    for col, w in zip("ABCDEFGHIJKL", (10, 28, 48, 18, 18, 18, 18, 18, 18, 20, 18, 46)):
        ws.column_dimensions[col].width = w
    return kq


def dung(d, dich, ver):
    wb = mo_mau("KQ2.2_Phan_tich_ho_so_cty")
    a = sheet_511(wb["KQ2_511_632"], d)
    k = kho_gia_thanh(wb, d)
    c = cong_no_tien_mat(wb, d)
    mh = kq2_them.mat_hang_va_ngay(wb, d)
    try:
        ton_kho_lau.them_sheet(wb, d.h, ton_kho_lau.phan_tich(d.h), "KQ2_Kho_Gia_thanh")
    except (ValueError, N.SaiHoSo) as e:
        d.ghi_chu.append(f"Không lập sheet kiểm tra tồn kho: {e}")
    doi = {f"KQ2_511_632!$G$21:$G$120": f"KQ2_511_632!$G$21:$G${a['cuoi']}", "KQ2_511_632!$H$21:$H$120": f"KQ2_511_632!$H$21:$H${a['cuoi']}",
           "KQ2_Cong_no_Tien_mat!$K$34:$K$48": f"KQ2_Cong_no_Tien_mat!$K$34:$K${c['cuoi_a']}",
           "KQ2_Cong_no_Tien_mat!$J$52:$J$66": f"KQ2_Cong_no_Tien_mat!$J${c['dau_b']}:$J${c['cuoi_b']}"}
    da = thay_vung(wb, doi)
    thieu = [x for x in doi if x not in da]
    if thieu:
        d.ghi_chu.append(f"Công thức tổng hợp KQ2.2 không thấy vùng cần mở rộng: {thieu}")
    dau_trang(wb, d, ver)
    wb.save(dich)
    return dict(dt=a, kho=k, cn=c, mh=mh)
