"""KQ2.1: đối chiếu GTGT, doanh thu, mua vào; người bán; TNCN."""
import collections

import kq2_them

from kq2_chung import MONEY, NA, TH, dau_trang, ghi_chu, hang, mo_mau, put, quy, so, tag, thay_vung, tv

HOAT_DONG = ("NNT đang hoạt động",)


def dong_nam(y):
    return 121 + (y - 2024) * 14


def gtgt(ws, d):
    tk = d.to_khai_gtgt
    thieu = [f"Q{q}/{y}" for y in d.ky for q in range(1, 5) if (y, q) not in tk]
    if thieu:
        d.ghi_chu.append(f"Thiếu tờ khai GTGT quý: {thieu}")
    giu = set()
    for y in d.ky:
        r0 = dong_nam(y)
        ws[f"A{r0}"].value = f"Năm {y}"
        giu |= set(range(r0, r0 + 14))
        for q in range(1, 5):
            x = tk.get((y, q))
            if x:
                for col, ma in zip("BCDEIKLMNOP", (26, 29, 30, 32, 33, 23, 25, 37, 38, 39, 42)):
                    put(ws, f"{col}{r0 + q}", so(x.get(f"ct{ma}")))
    dau = tk.get((d.ky[0], 1))
    if dau:
        put(ws, f"R{dong_nam(d.ky[0])}", so(dau.get("ct22")))
    for r in range(9, 149):
        if r not in giu or (r - 121) % 14 in range(5, 13):  # ẩn năm ngoài kỳ và dòng tháng
            ws.row_dimensions[r].hidden = True

    ws["A154"].value, ws["A155"].value = "Kỳ", "Quý / Năm"
    for r in range(156, 168):
        for col in ("A", "B", "C", "D", "E", "F", "G", "H", "I", "T", "U", "V", "W", "AA", "AB", "AC", "AG"):
            ws[f"{col}{r}"].value = None
    tong_quy = []
    for i, y in enumerate(d.ky):
        r0 = 156 + 5 * i
        for q in range(1, 5):
            r = r0 + q - 1
            x = tk.get((y, q))
            loc = lambda ds, c: [v for v in ds if v["chieu"] == c and v["nam"] == y and quy(v["ngay"]) == q]
            hb, bb, hm, bm = loc(d.hddt, "BAN"), loc(d.bang_ke, "BAN"), loc(d.hddt, "MUA"), loc(d.bang_ke, "MUA")
            tong = lambda ds, k: round(sum(v[k] for v in ds))
            put(ws, f"A{r}", f"Q{q}/{y}")
            vals = dict(B=tong(hb, "gt"), C=tong(hb, "thue"), D=tong(bb, "gt"), E=tong(bb, "thue"),
                        F=so(x.get("ct34")) if x else None, G=so(x.get("ct35")) if x else None)
            vals.update(T=f"Q{q}/{y}", U=tong(hm, "gt"), V=tong(bm, "gt"), W=so(x.get("ct23")) if x else None, AA=tong(hm, "thue"),
                        AB=tong(bm, "thue"), AC=so(x.get("ct24")) if x else None,
                        AG=round(sum(l["no"] for l in d.nkc if l["y"] == y and quy(l["gs"]) == q and l["tk"].startswith("133"))))
            for col, v in vals.items():
                if v is not None:
                    put(ws, f"{col}{r}", v, None if col in ("A", "T") else MONEY)
            tong_quy.append(dict(y=y, q=q, **vals))
        t = r0 + 4
        put(ws, f"A{t}", f"Năm {y}")
        for col in "BCDEFG":
            put(ws, f"{col}{t}", f"=SUM({col}{r0}:{col}{t - 1})", MONEY)
        tndn, dt01 = d.doanh_thu_tndn(y), d.bc(y, "KQKD", "01")
        for col, v in (("H", tndn), ("I", dt01)):
            if v is not None:
                put(ws, f"{col}{t}", v)
        ws[f"J{t}"] = (f'=IF(COUNT(B{t},D{t},F{t},H{t},I{t})<5,"Chưa đủ nguồn",'
                       f'IF(AND(B{t}=D{t},D{t}=F{t},F{t}=H{t},H{t}=I{t}),"Khớp","Lệch"))')
    for r in range(156 + 5 * len(d.ky), 166):
        ws.row_dimensions[r].hidden = True
    return tong_quy


def trang_thai(dong):
    if dong is None:
        return "Không có trong danh bạ"
    return dong.get("Trạng thái ĐKT tổ chức") or dong.get("Trạng thái ĐKT cá nhân") or "Không rõ"


def la_bat_thuong(tt):
    return tt not in HOAT_DONG and "đã hoàn thành thủ tục" not in tt and tt not in ("Không có trong danh bạ", "Chưa tra")


def ngay_doi(dong):
    if not dong:
        return None
    ds = [tv.ngay(dong.get(k)) for k in ("Tạm nghỉ từ ngày", "Ngày đóng trạng thái tổ chức", "Ngày đóng trạng thái cá nhân")]
    return next((x for x in ds if x), None)


def ncc(wb, d):
    ws = wb["KQ2_NCC_mua_vao"]
    f0, db = d.f0, d.danh_ba
    # I. công ty đang xét
    canh = TH.K1.tra_canh_bao(d.h)
    for r, ten, khoa in ((6, "F0", "F0: "), (7, "F1", "F1: "), (8, "Công an", "sổ Công an: ")):
        kq = canh.split(khoa)[1].split(";")[0] if khoa in canh else "CHƯA TRA"
        put(ws, f"C{r}", "Không có" if kq == "không có" else kq)
        put(ws, f"F{r}", f"Tra ngày lập; sổ cảnh báo sửa ngày {d.ngay_f0}" if r < 8 else "Sổ công văn Công an")
    # gộp theo người bán
    g = {}
    ghep = tv.ghep_hoa_don([dict(x) for x in d.hddt if x["chieu"] == "MUA"], [dict(x) for x in d.bang_ke if x["chieu"] == "MUA"])
    mot_nguon = collections.Counter(x["mst"] for x in ghep["chi_hddt"] + ghep["chi_bang_ke"])
    nguon_hd = [x for x in d.hddt if x["chieu"] == "MUA"]
    co_hddt = {x["mst"] for x in nguon_hd}
    them = [x for x in d.bang_ke if x["chieu"] == "MUA" and x["mst"] not in co_hddt]
    for x in nguon_hd + them:
        s = g.setdefault(x["mst"] or x["ten"], dict(mst=x["mst_hien"], khoa=x["mst"], ten=x["ten"], n=0, nam=collections.defaultdict(float), thue=0.0, ds=[]))
        s["n"] += 1
        s["nam"][x["nam"]] += x["gt"]
        s["thue"] += x["thue"]
        s["ds"].append(x)
    xep = sorted(g.values(), key=lambda s: -sum(s["nam"].values()))
    if len(xep) > 200:
        raise SystemExit("Hơn 200 người bán: mẫu KQ2_NCC_mua_vao không đủ dòng")
    for col, y in zip("EF", d.ky):
        ws[f"{col}17"].value = f"Mua {y}"
    for i, s in enumerate(xep):
        r = 18 + i
        cv = f0.get(s["khoa"]) if f0 is not None else None
        s["cv"], s["tt"] = cv, trang_thai(db.get(s["khoa"])) if db is not None else "Chưa tra"
        hang(ws, r, [i + 1, s["mst"], s["ten"], s["n"]], dang={"A": "0", "B": "@", "D": "0"})
        for col, y in zip("EF", d.ky):
            put(ws, f"{col}{r}", round(s["nam"].get(y, 0)))
        put(ws, f"H{r}", round(s["thue"]))
        put(ws, f"I{r}", ws[f"I{r}"].value, "0.00%")
        put(ws, f"J{r}", NA if f0 is None else "Có" if cv else "Không")
        put(ws, f"K{r}", "; ".join(cv) if cv else None)
        put(ws, f"M{r}", mot_nguon.get(s["khoa"], 0), "0")
    for r in range(18 + len(xep), 218):
        ws.row_dimensions[r].hidden = True
    # IV. trạng thái
    xau = [s for s in xep if la_bat_thuong(s["tt"])]
    nhom = collections.OrderedDict()
    for s in xau:
        nhom.setdefault(s["tt"], []).append(s)
    if len(nhom) > 2 or len(nhom) > 7 or len(xau) > 29:
        d.ghi_chu.append(f"Mục IV: {len(nhom)} trạng thái bất thường; mẫu chỉ có hai cặp cột, trạng thái từ thứ ba dồn vào cặp thứ hai")
    for col, y in zip("EF", d.ky):
        ws[f"{col}221"].value = f"Mua {y}"
    for i, (tt, ds) in enumerate(list(nhom.items())[:7]):
        r = 222 + i
        hang(ws, r, [i + 1, f"Trạng thái {i + 1}", tt, len(ds)], dang={"A": "0", "D": "0"})
        for col, y in zip("EF", d.ky):
            put(ws, f"{col}{r}", round(sum(s["nam"].get(y, 0) for s in ds)))
        put(ws, f"G{r}", round(sum(sum(s["nam"].values()) for s in ds)))
        put(ws, f"H{r}", round(sum(s["thue"] for s in ds)))
    if not nhom:
        put(ws, "B222", "Không có người bán ở trạng thái bất thường theo danh bạ" if db is not None else NA)
    for i, ten in enumerate(list(nhom)[:2]):
        ws[f"{'GI'[i]}230"].value = f"{ten} - Giá trị"
        ws[f"{'HJ'[i]}230"].value = f"{ten} - Thuế"
    thu_tu = list(nhom)
    for i, s in enumerate(xau[:29]):
        r = 231 + i
        ngay = ngay_doi(db.get(s["khoa"]))
        s["ngay_doi"] = ngay
        s["sau"] = sum(1 for x in s["ds"] if ngay and x["ngay"] >= ngay)
        hang(ws, r, [i + 1, s["mst"], s["ten"], s["n"]], dang={"A": "0", "B": "@", "D": "0"})
        if ngay:
            put(ws, f"E{r}", ngay)
            put(ws, f"F{r}", s["sau"], "0")
        k = min(thu_tu.index(s["tt"]), 1)
        put(ws, f"{'GI'[k]}{r}", round(sum(s["nam"].values())))
        put(ws, f"{'HJ'[k]}{r}", round(s["thue"]))
    for r in range(231 + max(len(xau), 1), 261):
        ws.row_dimensions[r].hidden = True

    # chi tiết hóa đơn
    w = wb["KQ2_NCC_chi_tiet_HD"]
    if w.max_row >= 8:
        w.delete_rows(8, w.max_row - 7)
    tong_bk = collections.Counter((x["so"], x["mst"]) for x in d.bang_ke if x["chieu"] == "MUA")
    rows = []
    for x in nguon_hd:
        rows.append((x, "Chung" if (x["so"], x["mst"]) in tong_bk else "Chỉ HĐĐT"))
    khoa_hd = {(x["so"], x["mst"]) for x in nguon_hd}
    rows += [(x, "Chỉ bảng kê") for x in d.bang_ke if x["chieu"] == "MUA" and (x["so"], x["mst"]) not in khoa_hd]
    rows.sort(key=lambda a: (a[0]["mst"], a[0]["ngay"], a[0]["so"]))
    for i, (x, nguon) in enumerate(rows):
        s = g.get(x["mst"] or x["ten"])
        cv = s and s.get("cv")
        hang(w, 8 + i, [i + 1, x["mst_hien"], x["ten"], x["so"], x["ngay"], x.get("hang"), round(x["gt"]), round(x["thue"]), nguon,
                        "Có - xem công văn" if cv else NA if f0 is None else "Không", "F0" if cv else "Không", s["tt"] if s else None],
             dang={"A": "0", "B": "@", "D": "@"}, ke=False)
    w["E5"].value = f'=IFERROR(SUMIF($K$8:$K${7 + len(rows)},"F*",$G$8:$G${7 + len(rows)})/SUM($G$8:$G${7 + len(rows)}),"")'
    w["G5"].value = "Top-5 người bán: xem mục II sheet KQ2_NCC_mua_vao"

    w = wb["IN07_NCC_CanhBao"]
    if w.max_row >= 3:
        w.delete_rows(3, w.max_row - 2)
    trung = [s for s in xep if s.get("cv")]
    hang(w, 3, [None, "A. Người nộp thuế đang xét: " + canh], ke=False)
    if not trung:
        put(w, "B4", "B. Không có người bán trùng sheet F0" if f0 is not None else "B. Chưa tra được sheet F0")
    for i, s in enumerate(trung):
        hang(w, 5 + i, [s["mst"], s["ten"], "F0", "F0", "CANH_BAO", "; ".join(s["cv"])], dang={"A": "@"})
    tong = sum(sum(s["nam"].values()) for s in xep)
    return dict(n=len(xep), tong=tong, top5=sum(sum(s["nam"].values()) for s in xep[:5]) / tong if tong else 0, trung_f0=len(trung), xau=xau,
                mot_nguon=sum(mot_nguon.values()), f0_chua_tra=f0 is None)


def tncn(ws, d):
    kq = {}
    for i, y in enumerate(d.ky):
        r = 8 + i
        put(ws, f"A{r}", y, "0")
        tk = d.to_khai_nam.get(("953", y))
        if not tk:
            put(ws, f"B{r}", NA)
            d.ghi_chu.append(f"Không có tờ khai quyết toán TNCN {y}")
            continue
        goc = tk[1]
        chinh = next(e for e in goc.iter() if tag(e) == "CTieuTKhaiChinh")
        m = {tag(x): so(x.text) for x in chinh.iter() if len(x) == 0 and tag(x).startswith("ct")}
        ds = {}
        for pl in ("PLuc_05_1_BK_QTT", "PLuc_05_2_BK_QTT"):
            ds[pl] = []
            for p in (e for e in goc.iter() if tag(e) == pl):
                for e in p.iter():
                    if tag(e) == "BKeCTietCNhan":
                        v = {tag(x): (x.text or "").strip() for x in e.iter() if len(x) == 0}
                        if v.get("ct07"):
                            ds[pl].append(v)
        a = [dict(ten=v["ct07"], mst=v.get("ct08", ""), cccd=v.get("ct09", ""), tnct=so(v.get("ct12")), bh=so(v.get("ct19")), thue=so(v.get("ct22")), bk="05-1")
             for v in ds["PLuc_05_1_BK_QTT"]]
        c = [dict(ten=v["ct07"], mst=v.get("ct08", ""), cccd=v.get("ct09", ""), tnct=so(v.get("ct11")), bh=0.0, thue=so(v.get("ct15")), bk="05-2")
             for v in ds["PLuc_05_2_BK_QTT"]]
        ids = [x["cccd"] for x in a + c if x["cccd"]]
        trung = len(ids) - len(set(ids))
        kq[y] = dict(a=a, c=c, ct16=m.get("ct16"), ct23=m.get("ct23"), trung=trung)
        put(ws, f"B{r}", m.get("ct16", 0), "0")
        if a or c:
            put(ws, f"C{r}", len(c), "0")
            put(ws, f"D{r}", m.get("ct23", 0))
            put(ws, f"E{r}", round(sum(x["thue"] for x in a + c)))
            put(ws, f"F{r}", sum(1 for x in c if x["tnct"] >= 2_000_000 and not x["thue"]), "0")
            put(ws, f"G{r}", trung, "0")
        else:
            put(ws, f"D{r}", m.get("ct23", 0))
            ghi_chu(ws, f"H{r}", f"Tờ khai {y} không kèm phụ lục 05-1, 05-2: chưa bóc được người lao động")
            d.ghi_chu.append(f"Tờ khai TNCN {y} không kèm phụ lục chi tiết")
    ghi_chu(ws, "A21", "Chưa có tệp tra cứu thu nhập nhiều nguồn, tờ khai TNCN quý: Phần II đến VI chưa đủ nguồn, để trống.")

    for i, y in enumerate(d.ky):
        r = 81 + i
        put(ws, f"A{r}", y, "0")
        dt10 = d.bc(y, "KQKD", "10")
        if dt10 is not None:
            put(ws, f"I{r}", dt10)
    ghi_chu(ws, "A93", "Không có tờ khai quý và chỉ tiêu chi phí lương riêng trên BCTC: cột B, C, J để trống.")

    r_tong, r_ct = 132, 138
    for y, v in kq.items():
        for dau, ds in (("05-1 không có bảo hiểm được trừ", [x for x in v["a"] if not x["bh"]]),
                        ("05-2 không khấu trừ thuế (TNCT từ 2 triệu)", [x for x in v["c"] if x["tnct"] >= 2_000_000 and not x["thue"]])):
            pl = v["a"] if dau.startswith("05-1") else v["c"]
            if not pl:
                continue
            hang(ws, r_tong, [y, dau, len(pl), len(ds), round(sum(x["tnct"] for x in ds))], dang={"A": "0", "C": "0", "D": "0"})
            r_tong += 1
            for x in ds:
                if r_ct > 157:
                    d.ghi_chu.append("Phần VII: nhiều người hơn số dòng của mẫu, chỉ ghi 20 người đầu")
                    break
                hang(ws, r_ct, [r_ct - 137, x["ten"], x["mst"], x["cccd"], y, x["bk"], dau, round(x["tnct"]), round(x["bh"]), round(x["thue"]), None, None, NA],
                     dang={"A": "0", "C": "@", "D": "@", "E": "0"})
                r_ct += 1
    return kq


def dung(d, dich, ver):
    wb = mo_mau("KQ2.1_Phan_tich_CQT")
    quy_so = gtgt(wb["KQ2_Doi_chieu_GTGT"], d)
    kn = ncc(wb, d)
    kt = tncn(wb["KQ2_TNCN_LD2"], d)
    kt_chu = kq2_them.loai_luong_chu(wb["KQ2_TNCN_LD2"], d, kt)
    thay_vung(wb, {})
    dau_trang(wb, d, ver)
    wb.save(dich)
    return dict(quy=quy_so, ncc=kn, tncn=kt, chu=kt_chu)
