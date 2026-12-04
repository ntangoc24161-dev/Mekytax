"""KQ2.1: đối chiếu GTGT, doanh thu, mua vào; người bán; TNCN."""
import collections
from copy import copy

from openpyxl.styles import Alignment, Font, PatternFill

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
    for r in range(156, max(168, 156 + 5 * len(d.ky))):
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
                        AG=round(sum(l["no"] for l in d.nkc if l["y"] == y and quy(l["gs"]) == q and l["tk"].startswith("133")))
                        if y in d.nam_nkc else None)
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
    for r in range(156 + 5 * len(d.ky), 166):  # ẩn dòng mẫu thừa khi kỳ ngắn
        ws.row_dimensions[r].hidden = True
    return tong_quy


def noi_them_ky(wb, d):
    """Phần II, III mẫu chỉ có 10 dòng (2 năm): thêm dòng, chép định dạng, công thức, định dạng có điều kiện, vùng của bảng tổng hợp."""
    from copy import copy

    from openpyxl.formula.translate import Translator
    cuoi = 155 + 5 * len(d.ky)
    if cuoi <= 165:
        return
    ws = wb["KQ2_Doi_chieu_GTGT"]
    ghi = ws["A169"].value
    for m in [m for m in ws.merged_cells.ranges if m.min_row >= 166]:
        ws.unmerge_cells(str(m))
    for r in range(166, max(cuoi, 169) + 4):
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).value = None
    for r in range(166, cuoi + 1):
        for c in range(1, ws.max_column + 1):
            goc, o = ws.cell(156, c), ws.cell(r, c)
            o._style = copy(goc._style)
            if isinstance(goc.value, str) and goc.value.startswith("="):
                o.value = Translator(goc.value, origin=goc.coordinate).translate_formula(o.coordinate)
    if ghi:
        o = ws.cell(cuoi + 3, 1, ghi)
        o._style = copy(ws["A168"]._style)
    cu = list(ws.conditional_formatting)
    ws.conditional_formatting = type(ws.conditional_formatting)()
    for cf in cu:
        vung = str(cf.sqref).replace("165", str(cuoi))
        for rule in cf.rules:
            ws.conditional_formatting.add(vung, rule)
    th = wb["KQ2_Tong_hop_co"]
    for row in th.iter_rows():
        for c in row:
            if isinstance(c.value, str) and "KQ2_Doi_chieu_GTGT!" in c.value:
                c.value = c.value.replace("$165", f"${cuoi}")


def nhom_cot(d):
    """Mẫu NCC có hai cột năm: kỳ dài thì gộp thành hai giai đoạn."""
    n = (len(d.ky) + 1) // 2
    return [d.ky[:n], d.ky[n:]] if len(d.ky) > 1 else [d.ky]


def ten_nhom(ys):
    return str(ys[0]) if len(ys) == 1 else f"{ys[0]}-{ys[-1]}"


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
    co_hd = {x["nam"] for x in d.hddt if x["chieu"] == "MUA"}  # chỉ so hai nguồn ở năm có HĐĐT
    ghep = tv.ghep_hoa_don([dict(x) for x in d.hddt if x["chieu"] == "MUA"], [dict(x) for x in d.bang_ke if x["chieu"] == "MUA" and x["nam"] in co_hd])
    mot_nguon = collections.Counter(x["mst"] for x in ghep["chi_hddt"] + ghep["chi_bang_ke"])
    nguon_hd = d.co_so("MUA")
    co_hddt = {x["mst"] for x in nguon_hd}
    them = [] if d.ten_co_so == "bảng kê" else [x for x in d.bang_ke if x["chieu"] == "MUA" and x["mst"] not in co_hddt]
    for x in nguon_hd + them:
        s = g.setdefault(x["mst"] or x["ten"], dict(mst=x["mst_hien"], khoa=x["mst"], ten=x["ten"], n=0, nam=collections.defaultdict(float), thue=0.0, ds=[]))
        s["n"] += 1
        s["nam"][x["nam"]] += x["gt"]
        s["thue"] += x["thue"]
        s["ds"].append(x)
    xep = sorted(g.values(), key=lambda s: -sum(s["nam"].values()))
    for s in xep:  # tra trạng thái cho mọi người bán, kể cả người không hiện riêng một dòng
        s["cv"] = f0.get(s["khoa"]) if f0 is not None else None
        s["tt"] = trang_thai(db.get(s["khoa"])) if db is not None else "Chưa tra"
    hien = xep
    if len(xep) > 200:  # mẫu có 200 dòng: 199 người bán lớn nhất, dòng cuối gộp phần còn lại (chi tiết ở KQ2_NCC_chi_tiet_HD)
        con = xep[199:]
        nam = collections.defaultdict(float)
        for s in con:
            for y, v in s["nam"].items():
                nam[y] += v
        gop = dict(mst="", khoa=None, ten=f"Các người bán còn lại ({len(con)} người, xem KQ2_NCC_chi_tiet_HD)", n=sum(s["n"] for s in con),
                   nam=nam, thue=sum(s["thue"] for s in con), ds=[], tt="", cv=[c for s in con for c in (s["cv"] or [])] or None)
        hien = xep[:199] + [gop]
        d.ghi_chu.append(f"KQ2_NCC_mua_vao: {len(xep)} người bán, dòng 200 gộp {len(con)} người bán nhỏ")
    nhom_y = nhom_cot(d)
    for col, ys in zip("EF", nhom_y):
        ws[f"{col}17"].value = f"Mua {ten_nhom(ys)}"
    if len(d.ky) > 2:  # chi tiết từng năm ở bên phải bảng
        for j, y in enumerate(d.ky):
            o = ws.cell(17, 15 + j, f"Mua {y}")
            o._style = copy(ws["E17"]._style)
            ws.column_dimensions[o.column_letter].width = 16
    for i, s in enumerate(hien):
        r = 18 + i
        cv = s["cv"]
        hang(ws, r, [i + 1, s["mst"], s["ten"], s["n"]], dang={"A": "0", "B": "@", "D": "0"})
        for col, ys in zip("EF", nhom_y):
            put(ws, f"{col}{r}", round(sum(s["nam"].get(y, 0) for y in ys)))
        if len(d.ky) > 2:
            for j, y in enumerate(d.ky):
                put(ws, ws.cell(r, 15 + j).coordinate, round(s["nam"].get(y, 0)))
        put(ws, f"H{r}", round(s["thue"]))
        put(ws, f"I{r}", ws[f"I{r}"].value, "0.00%")
        put(ws, f"J{r}", NA if f0 is None else "Có" if cv else "Không")
        put(ws, f"K{r}", "; ".join(cv) if cv else None)
        put(ws, f"M{r}", mot_nguon.get(s["khoa"], 0), "0")
    for r in range(18 + len(hien), 218):
        ws.row_dimensions[r].hidden = True
    # IV. trạng thái
    xau = [s for s in xep if la_bat_thuong(s["tt"])]
    nhom = collections.OrderedDict()
    for s in xau:
        nhom.setdefault(s["tt"], []).append(s)
    if len(nhom) > 2 or len(nhom) > 7 or len(xau) > 29:
        d.ghi_chu.append(f"Mục IV: {len(nhom)} trạng thái bất thường; mẫu chỉ có hai cặp cột, trạng thái từ thứ ba dồn vào cặp thứ hai")
    for col, ys in zip("EF", nhom_y):
        ws[f"{col}221"].value = f"Mua {ten_nhom(ys)}"
    for i, (tt, ds) in enumerate(list(nhom.items())[:7]):
        r = 222 + i
        hang(ws, r, [i + 1, f"Trạng thái {i + 1}", tt, len(ds)], dang={"A": "0", "D": "0"})
        for col, ys in zip("EF", nhom_y):
            put(ws, f"{col}{r}", round(sum(s["nam"].get(y, 0) for s in ds for y in ys)))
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


SHEET_DN = "KQ2_TNCN_Da_nguon"


def da_nguon(ws, d):
    """Phần II (người có thu nhập nơi khác) và phần V (người trên bảng kê không thấy trong tra cứu) của KQ2_TNCN_LD2,
    đủ danh sách ở sheet KQ2_TNCN_Da_nguon. Mẫu có 25 dòng phần II (24-48), 16 dòng phần V (96-111)."""
    dn = d.da_nguon
    nguoi = [(y, x) for y in sorted(dn) for x in dn[y]["nguoi"]]
    uu = {"sai_ten": 0, "trung_ma": 1, "sai_ma": 2, "khong_thay": 3}  # phần V chỉ 16 dòng: mã của người khác lên trước
    thieu = sorted(((y, b) for y in sorted(dn) for b in dn[y]["sai_lech"]), key=lambda t: (uu.get(t[1]["loai"], 9), t[0]))
    for i, (y, x) in enumerate(nguoi[:25]):
        hang(ws, 24 + i, [y, x["mst"], x["ten"], x["cccd"], x["noi_khac"][:250], x["mst_khac"], x["cqt_khac"], round(x["tnct_nnt"]), round(x["tnct_khac"]),
                          None, round(x["gtgc"]), round(x["bh"]), round(x["thue_kt"])], dang={"A": "0", "B": "@", "D": "@", "F": "@"})
    for i, (y, b) in enumerate(thieu[:16]):
        hang(ws, 96 + i, [i + 1, b["ten"], b["mst"], b["cccd"], y, b["bk"], round(b["tnct"]), b["ten_tc"], b["mst_tc"], b["cccd_tc"], b["noi_dung"]],
             cot="ABCDEFGHIJK", dang={"A": "0", "C": "@", "D": "@", "E": "0"})
    nam = ", ".join(map(str, sorted(dn)))
    ghi_chu(ws, "A21", f"Có tệp tra cứu thu nhập nhiều nơi năm {nam}. Phần II ghi {min(25, len(nguoi))}/{len(nguoi)} lượt người có thu nhập nơi khác, "
                       f"phần V ghi {min(16, len(thieu))}/{len(thieu)} người trên bảng kê sai lệch với tra cứu; đủ danh sách ở sheet {SHEET_DN}. Chưa có tờ khai TNCN quý.")
    if len(nguoi) > 25 or len(thieu) > 16:
        d.ghi_chu.append(f"{SHEET_DN}: mẫu KQ2_TNCN_LD2 không đủ dòng, danh sách đầy đủ ở sheet riêng")
    sheet_da_nguon(ws.parent, d, nguoi, thieu)


def sheet_da_nguon(wb, d, nguoi, thieu):
    ws = wb.create_sheet(SHEET_DN, wb.sheetnames.index("KQ2_TNCN_LD2") + 1)
    dn = d.da_nguon
    put(ws, "A1", f"{SHEET_DN}: THU NHẬP TNCN NHIỀU NƠI").font = Font(name="Times New Roman", size=12, bold=True)
    put(ws, "A2", f"MST: {d.h.mst} | Kỳ: {d.ky[0]}-{d.ky[-1]} | Nguồn: tệp tra cứu của cơ quan thuế (mục 3.3) và phụ lục 05-1, 05-2 quyết toán bản nộp sau cùng.")

    def dau(r, cots):
        for i, t in enumerate(cots):
            c = ws.cell(r, i + 1, t)
            c.font = Font(name="Times New Roman", size=10, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
            c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")

    put(ws, "A4", "I. TỔNG HỢP THEO NĂM").font = Font(name="Times New Roman", size=11, bold=True)
    dau(5, ["Năm", "Người trên bảng kê QTT", "Người thấy trong tra cứu", "TNCT tại công ty theo tra cứu", "Người có thu nhập nơi khác", "TNCT nơi khác",
            "Ủy quyền QT thay nhưng có HĐLĐ nơi khác", "Thu nhập nơi khác lớn hơn", "Còn thuế phải nộp toàn quốc [42]",
            "Mã thuộc người khác", "Một mã ghi cho nhiều người", "Khớp tên, sai mã", "Không thấy trong tra cứu", "TNCT các dòng sai lệch"])
    r = 6
    for y in sorted(dn):
        t = dn[y]["tom"]
        hang(ws, r, [y, t["so_bang_ke"], t["so_tra_cuu"], round(t["tnct_nnt_tra_cuu"]), t["nhieu_noi"], round(t["tnct_khac"]), t["uq_sai"], t["khac_lon_hon"],
                     t["con_pn"], t["sai_ten"], t["trung_ma"], t["sai_ma"], t["khong_thay"], round(t["tnct_sai_lech"])], cot="ABCDEFGHIJKLMN",
             dang={c: "0" for c in "ABCEGHIJKLM"})
        r += 1
    r += 1
    put(ws, f"A{r}", "II. NGƯỜI CÓ THU NHẬP Ở NƠI KHÁC (cùng năm)").font = Font(name="Times New Roman", size=11, bold=True)
    dau(r + 1, ["Năm", "MST cá nhân", "Họ và tên", "Số CCCD", "Nơi chi trả khác (MST, phụ lục)", "Số nơi khác", "TNCT tại công ty", "TNCT nơi khác",
                "TNCT toàn quốc [20]", "Giảm trừ gia cảnh (mọi nơi)", "Ủy quyền QT thay cho công ty", "Còn thuế phải nộp [42]", "Dấu hiệu"])
    r += 2
    for y, x in nguoi or [(None, None)]:
        if x is None:
            put(ws, f"A{r}", "Không có")
            r += 1
            break
        hang(ws, r, [y, x["mst"], x["ten"], x["cccd"], x["noi_khac"], x["so_noi_khac"], round(x["tnct_nnt"]), round(x["tnct_khac"]), round(x["tnct_tq"]),
                     round(x["gtgc"]), "Có" if x["uq"] else "Không", round(x["con_pn"]), x["dau_hieu"] or "Chỉ ghi nhận"],
             cot="ABCDEFGHIJKLM", dang={"A": "0", "B": "@", "D": "@", "F": "0"})
        r += 1
    r += 1
    put(ws, f"A{r}", "III. NGƯỜI TRÊN BẢNG KÊ QUYẾT TOÁN SAI LỆCH VỚI TRA CỨU (mã của người khác, một mã nhiều người, không thấy)").font = Font(name="Times New Roman", size=11, bold=True)
    dau(r + 1, ["Năm", "MST trên bảng kê", "Họ và tên trên bảng kê", "Số giấy tờ", "Phụ lục", "Ủy quyền QT thay", "TNCT trên bảng kê", "Họ tên theo tra cứu",
                "MST theo tra cứu", "CCCD theo tra cứu", "Nội dung sai lệch", "Cần làm"])
    r += 2
    for y, b in thieu or [(None, None)]:
        if b is None:
            put(ws, f"A{r}", "Không có")
            break
        hang(ws, r, [y, b["mst"], b["ten"], b["cccd"], b["bk"], "Có" if b["uq"] else "Không", round(b["tnct"]), b["ten_tc"], b["mst_tc"], b["cccd_tc"],
                     b["noi_dung"], "Đối chiếu CCCD bản chụp, HĐLĐ, bảng lương, chứng từ chi lương; xác minh người lao động thật"],
             cot="ABCDEFGHIJKL", dang={"A": "0", "B": "@", "D": "@", "I": "@", "J": "@"})
        r += 1
    for c, w in zip("ABCDEFGHIJKLM", (7, 13, 24, 15, 48, 9, 15, 15, 15, 15, 12, 13, 40)):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A6"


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
    if d.da_nguon:
        da_nguon(ws, d)
    else:
        ghi_chu(ws, "A21", "Chưa có tệp tra cứu thu nhập nhiều nguồn, tờ khai TNCN quý: Phần II đến VI chưa đủ nguồn, để trống.")

    for i, y in enumerate(d.ky):
        r = 81 + i
        put(ws, f"A{r}", y, "0")
        dt10 = d.bc(y, "KQKD", "10")
        if dt10 is not None:
            put(ws, f"I{r}", dt10)
    ghi_chu(ws, "A93", "Không có tờ khai quý và chỉ tiêu chi phí lương riêng trên BCTC: cột B, C, J để trống.")

    r_tong, r_ct = 132, 138
    if len(kq) > 2:
        ghi_chu(ws, "H130", "Bảng tổng hợp theo năm chỉ ghi các dòng có người có dấu hiệu.")
    for y, v in kq.items():
        for dau, ds in (("05-1 không có bảo hiểm được trừ", [x for x in v["a"] if not x["bh"]]),
                        ("05-2 không khấu trừ thuế (TNCT từ 2 triệu)", [x for x in v["c"] if x["tnct"] >= 2_000_000 and not x["thue"]])):
            pl = v["a"] if dau.startswith("05-1") else v["c"]
            if not pl or (len(kq) > 2 and not ds):
                continue
            if r_tong > 136:
                d.ghi_chu.append("Phần VII: bảng tổng hợp không đủ dòng cho mọi năm")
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
    noi_them_ky(wb, d)
    quy_so = gtgt(wb["KQ2_Doi_chieu_GTGT"], d)
    kn = ncc(wb, d)
    kt = tncn(wb["KQ2_TNCN_LD2"], d)
    kt_chu = kq2_them.loai_luong_chu(wb["KQ2_TNCN_LD2"], d, kt)
    thay_vung(wb, {})
    dau_trang(wb, d, ver)
    wb.save(dich)
    return dict(quy=quy_so, ncc=kn, tncn=kt, chu=kt_chu)
