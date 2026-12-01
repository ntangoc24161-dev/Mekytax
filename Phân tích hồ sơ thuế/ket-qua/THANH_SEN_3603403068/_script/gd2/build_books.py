"""Lệnh 1b (GĐ1): bóc IN08, IN09, IN10, IN11, IN13 từ sổ nguồn THANH_SEN 2024-2025.
Chỉ đọc nguồn G:. Ghi vào KQ1.2 v2 (sheet IN08..IN13). Chạy không --write là dry-run (chỉ kiểm tra).
"""
import sys, re, json, unicodedata, datetime as dt
from pathlib import Path
from collections import defaultdict
import xlrd
import openpyxl

SCR = Path(__file__).resolve().parent.parent
ENGINE = Path(r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\skills\phan-tich-ho-so-thue\engine")
sys.path.insert(0, str(ENGINE))
sys.path.insert(0, str(SCR))
from ingest.excel_hd import _parse_amount  # noqa: E402
import build_gd1 as b  # noqa: E402  (write_table, OUT)

BASE = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\2. HO SO NNT CUNG CAP")
F21 = BASE / "2.1. So ke toan tong hop va chi tiet"
F22 = BASE / "2.2. Kho - Chi phi - Gia thanh"
KQ = b.OUT / "KQ1.2_Kiem_ke_ho_so_NNT_3603403068_2024-2025_v2.xlsx"
YEARS = (2024, 2025)


def nfc(s):
    return unicodedata.normalize("NFC", str(s)).lower()


def find_file(folder, year, keyword):
    hits = [p for p in folder.iterdir() if p.is_file() and p.name.startswith(f"{year}_") and nfc(keyword) in nfc(p.name)]
    if len(hits) != 1:
        raise SystemExit(f"Không tìm đúng 1 file {year} '{keyword}' trong {folder}: {[h.name for h in hits]}")
    return hits[0]


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def rows_of(p):
    if p.suffix.lower() == ".xls":
        sh = xlrd.open_workbook(str(p)).sheet_by_index(0)
        return [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    return [["" if v is None else v for v in r] for r in ws.iter_rows(values_only=True)]


def num(v):
    if v in (None, ""):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    x = _parse_amount(str(v))
    return 0.0 if x is None else x


def isnum(v):
    if isinstance(v, (int, float)):
        return True
    return v not in (None, "") and _parse_amount(str(v)) is not None


def pdate(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()[:10]
    for f in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def txt(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def col_of(row, text):
    t = norm(text)
    for i, c in enumerate(row):
        if norm(c) == t:
            return i
    return None


def need(name, *vals):
    for v in vals:
        if v is None:
            raise SystemExit(f"Thiếu cột {name}")


# ---------- Sổ cái S03b (IN08, IN13) ----------
def parse_so_cai(p, year):
    rows = rows_of(p)
    c_dg = col_of(rows[8], "Diễn giải")
    c_tkdu = col_of(rows[8], "Số hiệu TK đối ứng")
    c_ct = col_of(rows[9], "Số hiệu")
    c_dct = col_of(rows[9], "Ngày, tháng")
    c_no = col_of(rows[9], "Nợ")
    c_co = col_of(rows[9], "Có")
    need("sổ cái", c_dg, c_tkdu, c_ct, c_dct, c_no, c_co)
    blocks, cur = {}, None
    for r in rows[10:]:
        a = norm(r[0])
        if a.startswith("tài khoản"):
            cur = None
            for cell in r[1:]:
                m = re.match(r"\s*(\d+)\s*-", str(cell))
                if m:
                    cur = m.group(1)
                    break
            if cur is None:
                raise SystemExit(f"Không đọc được mã TK ở dòng {r}")
            blocks[cur] = {"acct": cur, "year": year, "dk": None, "ck": None, "cs": None, "txn": [], "file": p.name}
            continue
        if cur is None:
            continue
        B = blocks[cur]
        lab = next((norm(x) for x in r[:12] if norm(x).startswith("- ")), "")
        if lab.startswith("- số dư đầu kỳ"):
            B["dk"] = (num(r[c_no]), num(r[c_co]))
        elif lab.startswith("- số dư cuối kỳ"):
            B["ck"] = (num(r[c_no]), num(r[c_co]))
        elif lab.startswith("- cộng số phát sinh"):
            B["cs"] = (num(r[c_no]), num(r[c_co]))
        elif lab:
            continue
        else:
            d = pdate(r[0])
            ct = txt(r[c_ct]) if r[c_ct] not in (None, "") else ""
            if d and ct:
                B["txn"].append(dict(gs=d, ct=ct, dct=pdate(r[c_dct]) or d, dg=txt(r[c_dg]),
                                     tkdu=txt(r[c_tkdu]), no=num(r[c_no]), co=num(r[c_co])))
    return blocks


# ---------- Sổ quỹ tiền mặt S07a (IN10) ----------
def parse_quy_tien_mat(p, year):
    rows = rows_of(p)
    h = next(i for i, r in enumerate(rows) if norm(r[0]) == "ngày hạch toán")
    H, S = rows[h], rows[h + 1]
    c_dct = col_of(H, "Ngày chứng từ")
    c_pt = col_of(H, "Số phiếu thu")
    c_pc = col_of(H, "Số phiếu chi")
    c_dg = col_of(H, "Diễn giải")
    c_tk = col_of(H, "Tài khoản")
    c_tkdu = col_of(H, "TK đối ứng")
    c_no = col_of(S, "Nợ")
    c_co = col_of(S, "Có")
    c_nn = col_of(H, "Người nhận/Người nộp")
    need("quỹ tiền mặt", c_dct, c_pt, c_pc, c_dg, c_tk, c_tkdu, c_no, c_co)
    out = []
    for r in rows[h + 2:]:
        d = pdate(r[0])
        if not d or txt(r[c_tk]) != "1111":
            continue
        out.append(dict(dct=pdate(r[c_dct]) or d, pt=txt(r[c_pt]) if r[c_pt] not in (None, "") else "",
                        pc=txt(r[c_pc]) if r[c_pc] not in (None, "") else "", dg=txt(r[c_dg]),
                        tkdu=txt(r[c_tkdu]), no=num(r[c_no]), co=num(r[c_co]),
                        nn=txt(r[c_nn]) if c_nn is not None and r[c_nn] not in (None, "") else ""))
    return out


# ---------- Sổ tiền gửi S08 (IN11) ----------
def parse_tien_gui(p, year):
    rows = rows_of(p)
    h = next(i for i, r in enumerate(rows) if norm(r[0]) == "ngày hạch toán")
    H = rows[h]
    c_dct = col_of(H, "Ngày chứng từ")
    c_sct = col_of(H, "Số chứng từ")
    c_dg = col_of(H, "Diễn giải")
    c_tkdu = col_of(H, "TK đối ứng")
    c_thu = col_of(H, "Thu")
    c_chi = col_of(H, "Chi")
    need("sổ tiền gửi", c_dct, c_sct, c_dg, c_tkdu, c_thu, c_chi)
    acct, out, accts = "", [], set()
    for r in rows[h + 1:]:
        a = norm(r[0])
        if a.startswith("tài khoản ngân hàng"):
            m = re.search(r":\s*(.+)$", str(r[0]))
            acct = m.group(1).strip() if m else ""
            accts.add(acct)
            continue
        d = pdate(r[0])
        if not d:
            continue
        out.append(dict(gs=d, dct=pdate(r[c_dct]) or d, sct=txt(r[c_sct]), dg=txt(r[c_dg]), tkdu=txt(r[c_tkdu]),
                        thu=num(r[c_thu]), chi=num(r[c_chi]), tk=acct))
    return out, accts


# ---------- Bán hàng: lấy MST và mã hàng theo số chứng từ (để gắn vào IN13) ----------
def parse_ban_hang(p):
    rows = rows_of(p)
    h = next(i for i, r in enumerate(rows) if col_of(r, "Số chứng từ") is not None)
    H = rows[h]
    c_ct = col_of(H, "Số chứng từ")
    c_mst = col_of(H, "Mã số thuế")
    c_mh = col_of(H, "Mã hàng")
    m = {}
    for r in rows[h + 1:]:
        ct = txt(r[c_ct]) if r[c_ct] not in (None, "") else ""
        if ct and ct not in m:
            m[ct] = (txt(r[c_mst]) if r[c_mst] not in (None, "") else "",
                     txt(r[c_mh]) if r[c_mh] not in (None, "") else "")
    return m


# ---------- Tồn kho (IN09) ----------
def parse_ton_kho(p, year):
    rows = rows_of(p)
    h = next(i for i, r in enumerate(rows) if col_of(r, "Mã hàng") is not None)
    H = rows[h]
    c_code = col_of(H, "Mã hàng")
    c_name = col_of(H, "Tên hàng")
    starts = sorted((col_of(H, lab), k) for lab, k in
                    [("Đầu kỳ", "dk"), ("Nhập kho", "nh"), ("Xuất kho", "xu"), ("Cuối kỳ", "cu")])
    need("tồn kho", c_code, c_name, starts[0][0])
    ends = [s for s, _ in starts[1:]] + [10 ** 6]
    spans = [(s, e, k) for (s, k), e in zip(starts, ends)]

    def nums_of(r):
        # Mỗi nhóm (Đầu kỳ/Nhập/Xuất/Cuối) có 2 số: Số lượng, Giá trị, lấy theo vị trí nhóm.
        out = []
        for s, e, _ in spans:
            vals = [x for x in r[s:min(e, len(r))] if isnum(x)]
            vals = (vals + [0.0, 0.0])[:2]
            out += [num(vals[0]), num(vals[1])]
        return out

    items, totals = [], None
    for r in rows[h + 1:]:
        if sum(isnum(x) for x in r[starts[0][0]:]) < 4:
            continue
        nums = nums_of(r)
        # Dòng cộng của phần mềm (không phải mặt hàng): ghi làm dòng tổng, không cộng vào chi tiết.
        if any(norm(x).startswith(("tên kho", "cộng nhóm", "tổng cộng", "số dòng")) for x in r[:3]):
            totals = nums
            continue
        code = txt(r[c_code]) if r[c_code] not in (None, "") else ""
        if not code:
            continue
        items.append(dict(code=code, name=txt(r[c_name]), nums=nums))
    return items, totals


# ---------- Tổng hợp chi phí theo hợp đồng (IN09 phần chi phí) ----------
def parse_chi_phi(p, year):
    rows = rows_of(p)
    h = next(i for i, r in enumerate(rows) if norm(r[0]) == "số hợp đồng")
    H = rows[h]
    c_kh = col_of(H, "Khách hàng")
    c_lk = col_of(H, "Lũy kế chi phí")
    need("chi phí", c_kh, c_lk)
    out = []
    for r in rows[h + 1:]:
        so = txt(r[0]) if r[0] not in (None, "") else ""
        if not so or not any(isnum(x) for x in r[1:]):
            continue
        out.append(dict(so=so, kh=txt(r[c_kh]), lk=num(r[c_lk])))
    return out


def nhom_nvu(tk):
    rules = [
        (("152", "153", "155", "156"), "Mua hàng hóa, vật tư"),
        (("133",), "Thuế GTGT đầu vào"),
        (("331",), "Trả người bán"),
        (("333", "3334", "3339"), "Nộp thuế, phí"),
        (("334", "3341", "338"), "Lương, bảo hiểm"),
        (("1541", "154", "621", "622", "627"), "Chi phí sản xuất"),
        (("641", "642", "6"), "Chi phí khác (6xx)"),
        (("131",), "Hoàn tiền khách hàng"),
        (("811", "635"), "Chi khác"),
        (("112",), "Chuyển tiền ngân hàng"),
    ]
    for pre, lab in rules:
        if tk.startswith(pre):
            return lab
    return "Khác, cần xem"


def main(write):
    report = {}
    # file nguồn
    s03b = {y: find_file(F21, y, "s03b") for y in YEARS}
    qtm = {y: find_file(F21, y, "quy_tien_mat") for y in YEARS}
    tg = {y: find_file(F21, y, "gui_ngan_hang") for y in YEARS}
    bh = {y: find_file(F21, y, "chi_tiet_ban_hang") for y in YEARS}
    tk = {y: find_file(F22, y, "ton_kho") for y in YEARS}
    cp = {y: find_file(F22, y, "chi ph") for y in YEARS}

    so_cai = {y: parse_so_cai(s03b[y], y) for y in YEARS}
    ban = {}
    for y in YEARS:
        ban.update(parse_ban_hang(bh[y]))

    IN08, IN13 = [], []
    for y in YEARS:
        for acct, B in so_cai[y].items():
            level = "cấp 3 số" if len(acct) == 3 else "cấp chi tiết"
            mon = defaultdict(lambda: [0.0, 0.0])
            for t in B["txn"]:
                mon[t["gs"].month][0] += t["no"]
                mon[t["gs"].month][1] += t["co"]
            tot_no = sum(v[0] for v in mon.values())
            tot_co = sum(v[1] for v in mon.values())
            cs = B["cs"] or (tot_no, tot_co)
            dk, ck = B["dk"] or (None, None), B["ck"] or (None, None)
            IN08.append({"Nam": y, "Thang": 0, "TK": acct, "PS_No": cs[0], "PS_Co": cs[1],
                         "Du_No_DK": dk[0] if dk[0] is not None else "", "Du_No_CK": ck[0] if ck[0] is not None else "",
                         "Du_Co_CK": ck[1] if ck[1] is not None else "",
                         "Nguon_so": f"S03b sổ cái, TK {acct} ({level}), dòng 'Cả năm'", "File_nguon": B["file"]})
            for m in sorted(mon):
                IN08.append({"Nam": y, "Thang": m, "TK": acct, "PS_No": mon[m][0], "PS_Co": mon[m][1],
                             "Du_No_DK": "", "Du_No_CK": "", "Du_Co_CK": "",
                             "Nguon_so": f"S03b sổ cái, TK {acct} ({level})", "File_nguon": B["file"]})
            if acct in ("511", "632"):
                for t in B["txn"]:
                    mst, mh = ban.get(t["ct"], ("", "")) if acct == "511" else ("", "")
                    IN13.append({"Nam": y, "Thang": t["gs"].month, "Ngay_CT": t["dct"], "So_CT": t["ct"],
                                 "TK": acct, "TK_doi_ung": t["tkdu"], "Ma_hang": mh, "Dien_giai": t["dg"],
                                 "MST_doi_tuong": mst, "So_luong": None, "PS_Co": t["co"], "PS_No": t["no"],
                                 "Ky_hieu_HD_LQ": None, "So_HD_LQ": None, "Khoa_ghep": None,
                                 "PS_632_khop": None, "PS_511_khop": None, "Lai_gop_dong": None,
                                 "Trang_thai_ghep": "Chưa ghép", "File_nguon": B["file"]})

    # IN10: chi tiền mặt (Có của TK 1111)
    IN10, qtm_chk = [], {}
    for y in YEARS:
        recs = parse_quy_tien_mat(qtm[y], y)
        qtm_chk[y] = {"dong": len(recs), "no": sum(r["no"] for r in recs), "co": sum(r["co"] for r in recs)}
        for r in recs:
            if r["co"] > 0:
                IN10.append({"Ngay_CT": r["dct"], "Nam": y, "So_phieu_chi": r["pc"], "TK_doi_ung": r["tkdu"],
                             "MST_doi_tuong": "", "Ten_doi_tuong": r["nn"], "Dien_giai": r["dg"],
                             "So_tien": r["co"], "Nhom_nghiep_vu": nhom_nvu(r["tkdu"]),
                             "Co_HD_hop_le": "Chưa đối chiếu", "Danh_gia": "Chưa kiểm tra HĐ",
                             "File_nguon": qtm[y].name})

    # IN11: sổ tiền gửi (sổ kế toán, KHÔNG phải sao kê ngân hàng)
    IN11, tg_chk, tg_accts = [], {}, set()
    for y in YEARS:
        recs, accts = parse_tien_gui(tg[y], y)
        tg_accts |= accts
        tg_chk[y] = {"dong": len(recs), "thu": sum(r["thu"] for r in recs), "chi": sum(r["chi"] for r in recs),
                     "tai_khoan_trong_so": sorted(accts)}
        for r in recs:
            if r["thu"] or r["chi"]:
                stk, _, nh = r["tk"].partition(" - ")
                IN11.append({"Ngay": r["dct"], "Nam": y, "Ngan_hang": nh.strip() or "Chưa ghi trong sổ", "So_TK": stk.strip(),
                             "Dien_giai": r["dg"], "Ghi_no": r["thu"], "Ghi_co": r["chi"], "MST_doi_tac": "",
                             "Ten_doi_tac": "", "So_UNC": r["sct"], "So_HD_lien_quan": "",
                             "Dinh_dang_goc": "xls sổ tiền gửi (S08)",
                             "Do_tin_cay_trich": "Sổ kế toán, chưa đối sao kê ngân hàng",
                             "File_nguon": tg[y].name})

    # IN09: tồn kho + tổng hợp chi phí theo hợp đồng
    IN09, tk_chk = [], {}
    for y in YEARS:
        items, totals = parse_ton_kho(tk[y], y)
        sums = [sum(i["nums"][k] for i in items) for k in range(8)] if items else [0] * 8
        tk_chk[y] = {"mat_hang": len(items), "tong_dong_nguon": totals, "tong_cong_cuoi_TT": sums[7], "tong_cong_cuoi_SL": sums[6]}
        for i in items:
            n = i["nums"]
            IN09.append({"Nam": y, "Nhom_hang": f"{i['code']} | {i['name']}", "Ton_DK_SL": n[0], "Ton_DK_TT": n[1],
                         "Nhap_SL": n[2], "Nhap_TT": n[3], "Xuat_SL": n[4], "Xuat_TT": n[5],
                         "Ton_CK_SL": n[6], "Ton_CK_TT": n[7], "SL_SP_SX": None, "CP_621": None, "CP_622": None,
                         "CP_627": None, "Gia_thanh_154": None, "File_nguon": tk[y].name})
    cp_chk = {}
    for y in YEARS:
        recs = parse_chi_phi(cp[y], y)
        cp_chk[y] = {"hop_dong": len(recs), "luy_ke": sum(r["lk"] for r in recs)}
        for r in recs:
            IN09.append({"Nam": y, "Nhom_hang": f"HĐ {r['so']} | {r['kh']}", "Ton_DK_SL": None, "Ton_DK_TT": None,
                         "Nhap_SL": None, "Nhap_TT": None, "Xuat_SL": None, "Xuat_TT": None, "Ton_CK_SL": None,
                         "Ton_CK_TT": None, "SL_SP_SX": None, "CP_621": None, "CP_622": None, "CP_627": None,
                         "Gia_thanh_154": r["lk"], "File_nguon": cp[y].name})

    # ---------- kiểm tra đối chiếu ----------
    ctrl = {}
    for y in YEARS:
        B = so_cai[y]
        q = B.get("1111")
        cs1111 = q["cs"] if q else None
        ctrl[f"{y} tiền mặt: S07a chi(Có) vs sổ cái 1111 Có"] = (qtm_chk[y]["co"], cs1111[1] if cs1111 else None)
        ctrl[f"{y} tiền mặt: S07a thu(Nợ) vs sổ cái 1111 Nợ"] = (qtm_chk[y]["no"], cs1111[0] if cs1111 else None)
        sub112 = [B[a]["cs"] for a in B if a.startswith("112") and len(a) == 5 and B[a]["cs"]]
        par112 = B["112"]["cs"] if "112" in B and B["112"]["cs"] else None
        ctrl[f"{y} ngân hàng: S08 Thu vs sổ cái 112 Nợ"] = (tg_chk[y]["thu"], par112[0] if par112 else None)
        ctrl[f"{y} ngân hàng: S08 Chi vs sổ cái 112 Có"] = (tg_chk[y]["chi"], par112[1] if par112 else None)
        ctrl[f"{y} ngân hàng: tổng TK con 1121x Nợ (sổ cái)"] = (sum(x[0] for x in sub112), None)
        s511 = B["511"]["cs"] if "511" in B else None
        kids511 = sum(B[a]["cs"][1] for a in B if a.startswith("511") and len(a) == 4 and B[a]["cs"])
        ctrl[f"{y} doanh thu: TK 511 Có vs cộng TK con 5111-5113"] = (s511[1] if s511 else None, kids511)
        s632 = B["632"]["cs"] if "632" in B else None
        kids632 = sum(B[a]["cs"][0] for a in B if a.startswith("632") and len(a) == 4 and B[a]["cs"])
        ctrl[f"{y} giá vốn: TK 632 Nợ vs cộng TK con 632x"] = (s632[0] if s632 else None, kids632)
        ctrl[f"{y} tồn kho: cộng dòng hàng cuối TT vs dòng tổng nguồn"] = (
            tk_chk[y]["tong_cong_cuoi_TT"], tk_chk[y]["tong_dong_nguon"][7] if tk_chk[y]["tong_dong_nguon"] else None)
        ctrl[f"{y} bán hàng: sổ cái 511 dòng vs số chứng từ có MST"] = (
            sum(1 for r in IN13 if r["Nam"] == y and r["TK"] == "511"),
            sum(1 for r in IN13 if r["Nam"] == y and r["TK"] == "511" and r["MST_doi_tuong"]))

    report = {"dem_dong": {"IN08": len(IN08), "IN09": len(IN09), "IN10": len(IN10), "IN11": len(IN11), "IN13": len(IN13)},
              "tien_mat": qtm_chk, "tien_gui": tg_chk, "tien_gui_tai_khoan": sorted(tg_accts),
              "ton_kho": tk_chk, "chi_phi_hd": cp_chk,
              "doi_chieu": {k: [v[0], v[1]] for k, v in ctrl.items()}}
    print(json.dumps(report, ensure_ascii=False, indent=1, default=str))
    (SCR / "gd2" / "controls.json").write_text(json.dumps(report, ensure_ascii=False, indent=1, default=str), encoding="utf-8")

    if not write:
        print("DRY-RUN: chưa ghi file. Chạy lại với --write để ghi vào KQ1.2 v2.")
        return

    wb = openpyxl.load_workbook(KQ)
    for name, rows in [("IN08_So_KeToan", IN08), ("IN09_Kho_GiaThanh", IN09), ("IN10_Chi_tien_mat", IN10),
                       ("IN11_Sao_ke_NH", IN11), ("IN13_So_511_632", IN13)]:
        clean = [{k: (None if v == "" else v) for k, v in r.items()} for r in rows]
        b.write_table(wb[name], 2, clean)
    wb.save(KQ)
    print("Đã ghi:", KQ)


if __name__ == "__main__":
    main(write="--write" in sys.argv)
