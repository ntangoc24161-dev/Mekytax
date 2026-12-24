"""Sao kê ngân hàng: đọc tệp, đối chiếu sổ TK 112 theo tháng, ghép hóa đơn mua với giao dịch chi, tìm đối tác vừa thu vừa chi.

Dùng chung cho mọi hồ sơ. Nguồn khai trong cấu hình: `nguon.sao_ke` là mẫu đường dẫn, có thể chứa {nam}, ví dụ
    "2. HO SO NNT CUNG CAP/2.3*/*/LichSuTaiKhoan_{nam}.Q*.xlsx"
Mỗi tệp một tài khoản, bố cục: dòng "Số tài khoản / Account No.", dòng tiêu đề có STT, ngày giao dịch, phát sinh nợ
(tiền ra), phát sinh có (tiền vào), số dư, diễn giải. Cột nhận theo tên tiêu đề, không theo vị trí.

Không có số liệu viết sẵn. Kết quả chỉ là điểm cần xem, không kết luận vi phạm.
"""
import collections
import datetime as dt
import re
import sys
import unicodedata
from pathlib import Path

D = Path(__file__).resolve().parent
sys.path[:0] = [str(D.parents[1] / "kiem-tra-cong-ho-so/scripts")]
import thu_vien as tv  # noqa: E402

# từ chung trong tên doanh nghiệp, bỏ đi khi so tên người bán với diễn giải ngân hàng
TU_CHUNG = {
    "CONG", "TY", "TNHH", "CO", "PHAN", "CP", "MTV", "MOT", "THANH", "VIEN", "THUONG", "MAI", "DICH", "VU", "SAN", "XUAT", "VA",
    "DAU", "TU", "XAY", "DUNG", "DOANH", "NGHIEP", "NHAN", "HOP", "DANH", "GIA", "TAP", "DOAN", "VAN", "TAI", "KINH", "SX", "TM", "DV",
}
RUT_TM = ("RUT TM", "RUT TIEN", "CTK RUT")
NOP_TM = ("NOP TM", "NOP TIEN MAT", "NOP TIEN")
# diễn giải của ngân hàng, không phải đối tác
KHONG_PHAI_DOI_TAC = ("PHI ", "LAI TIEN GUI", "THUE GTGT", "NAPAS")
CHUYEN_TK = ("CHUYEN TIEN SANG TK", "CHUYEN SANG TK", "TK EXIMBANK", "CHUYEN KHOAN NOI BO", "CHUYEN TIEN TU TK", "SANG TK")


def khong_dau(s):
    s = unicodedata.normalize("NFD", str(s or "").upper().replace("Đ", "D"))
    return re.sub(r"\s+", " ", "".join(c for c in s if not unicodedata.combining(c))).strip()


def _so(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v or "").strip().replace(",", "").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _ngay(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return tv.ngay(str(v or "")[:10])


def tu_khoa(ten, so_tu=2):
    """Các từ đặc trưng đầu tiên của tên (không dấu, bỏ từ chung) để dò trong diễn giải ngân hàng."""
    t = [w for w in re.findall(r"[A-Z0-9]+", khong_dau(ten)) if w not in TU_CHUNG and len(w) > 1]
    return t[:so_tu]


def doc(p):
    """{tk, gd:[dict(ngay, no, co, du, dg, tk)]} của một tệp sao kê. no = tiền ra, co = tiền vào."""
    cac = tv.cac_sheet(p)
    for ten, rows in cac:
        h = next((i for i, r in enumerate(rows[:40])
                  if any(tv.chuan(c).startswith("stt") for c in r) and any("debit" in tv.chuan(c) or "phát sinh nợ" in tv.chuan(c) for c in r)), None)
        if h is None:
            continue
        H = [tv.chuan(c) for c in rows[h]]

        def cot(*tu):
            return next((i for i, c in enumerate(H) if any(t in c for t in tu)), None)

        c_ng = cot("ngày giờ", "transaction date")
        if c_ng is None:
            c_ng = cot("ngày")
        c_no, c_co, c_du, c_dg = cot("phát sinh nợ", "debit"), cot("phát sinh có", "credit"), cot("số dư", "balance"), cot("diễn giải", "description")
        if None in (c_ng, c_no, c_co):
            continue
        tk = ""
        for r in rows[:h]:
            for i, c in enumerate(r):
                if "account no" in tv.chuan(c) or "số tài khoản" in tv.chuan(c):
                    tk = next((str(x).strip() for x in r[i + 1:] if str(x).strip() and not re.search(r"loại tiền|currency", tv.chuan(x))), "")
                    break
            if tk:
                break
        gd = []
        for r in rows[h + 1:]:
            if not (r and re.fullmatch(r"\d+(\.0+)?", str(r[0]).strip())):
                continue
            ng = _ngay(r[c_ng])
            if not ng:
                continue
            gd.append(dict(ngay=ng, no=_so(r[c_no]), co=_so(r[c_co]), du=_so(r[c_du]) if c_du is not None else 0.0,
                           dg=str(r[c_dg] if c_dg is not None and c_dg < len(r) else "").strip(), tk=tk, tep=Path(p).name))
        return dict(tk=tk, gd=gd)
    raise ValueError(f"{Path(p).name}: không nhận ra bố cục sao kê (cần dòng tiêu đề có STT, phát sinh nợ, phát sinh có)")


def gop(cac_tep):
    """Gộp nhiều tệp; hai tệp chép trùng giao dịch thì chỉ giữ một."""
    ra, thay, loi = [], set(), []
    for p in cac_tep:
        try:
            k = doc(p)
        except (ValueError, OSError) as e:
            loi.append(f"{Path(p).name}: {e}")
            continue
        for g in k["gd"]:
            khoa = (g["tk"], g["ngay"], g["no"], g["co"], g["du"], g["dg"])
            if khoa not in thay:
                thay.add(khoa)
                ra.append(g)
    ra.sort(key=lambda g: g["ngay"])
    return ra, loi


def pham_vi(gd):
    """{tk: (ngày đầu, ngày cuối)}."""
    ra = {}
    for g in gd:
        a, b = ra.get(g["tk"], (g["ngay"], g["ngay"]))
        ra[g["tk"]] = (min(a, g["ngay"]), max(b, g["ngay"]))
    return ra


def thang_day_du(gd, le=5):
    """Tháng mà sao kê phủ gần trọn tháng (thiếu không quá `le` ngày hai đầu): {(năm, tháng)}."""
    kq = set()
    for tk, (a, b) in pham_vi(gd).items():
        d = dt.date(a.year, a.month, 1)
        while d <= b:
            cuoi = (dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1) - dt.timedelta(days=1))
            if a <= d + dt.timedelta(days=le) and b >= cuoi - dt.timedelta(days=le):
                kq.add((d.year, d.month))
            d = cuoi + dt.timedelta(days=1)
    return kq


def doi_chieu_so(gd, nkc, dung_sai=1_000_000, tien_to="112"):
    """So tiền vào, ra theo tháng giữa sao kê và sổ nhật ký chung TK 112. Trả tháng lệch quá dung sai.
    nkc: dòng sổ có y, gs (ngày hạch toán), tk, no, co."""
    ss = collections.defaultdict(lambda: [0.0, 0.0])
    for g in gd:
        ss[(g["ngay"].year, g["ngay"].month)][0] += g["co"]
        ss[(g["ngay"].year, g["ngay"].month)][1] += g["no"]
    so = collections.defaultdict(lambda: [0.0, 0.0])
    for l in nkc:
        if l["tk"].startswith(tien_to) and l.get("gs"):
            so[(l["gs"].year, l["gs"].month)][0] += l["no"]
            so[(l["gs"].year, l["gs"].month)][1] += l["co"]
    ra = []
    for k in sorted(thang_day_du(gd)):
        a, b = ss.get(k, [0.0, 0.0]), so.get(k, [0.0, 0.0])
        lt, lc = b[0] - a[0], b[1] - a[1]
        if abs(lt) > dung_sai or abs(lc) > dung_sai:
            ra.append(dict(y=k[0], m=k[1], sk_thu=a[0], sk_chi=a[1], so_thu=b[0], so_chi=b[1], lech_thu=lt, lech_chi=lc))
    return ra


def khop_hoa_don(hoa_don, gd, nguong, cho_truoc=30, cho_sau=120, dung_sai=1000):
    """Ghép hóa đơn mua đạt ngưỡng với giao dịch tiền ra.
    hoa_don: dict có mst, ngay, gt, thue, ten, so. nguong(ngay) -> số tiền ngưỡng.
    Trả dict: khop, doi_tuong (có giao dịch nhắc tên người bán nhưng khác số tiền), khong_thay, ngoai (ngoài kỳ sao kê), cuoi_ky, thang_thieu."""
    pv = pham_vi(gd)
    if not pv:
        return dict(khop=[], doi_tuong=[], khong_thay=[], ngoai=list(hoa_don), cuoi_ky=[], tong=0)
    dau = min(a for a, _ in pv.values())
    cuoi = max(b for _, b in pv.values())
    day_du = thang_day_du(gd)
    chi = [g for g in gd if g["no"] > 0]
    dung = set()
    ra = dict(khop=[], doi_tuong=[], khong_thay=[], ngoai=[], cuoi_ky=[], thang_thieu=[])
    ds = [x for x in hoa_don if x.get("ngay") and x["gt"] + x.get("thue", 0) >= nguong(x["ngay"])]
    # nhóm cùng người bán, cùng ngày: thường trả một lần
    nhom = collections.defaultdict(list)
    for x in ds:
        nhom[(x["mst"], x["ngay"])].append(x)
    for (m, ng), cac in sorted(nhom.items(), key=lambda kv: kv[0][1]):
        if ng < dau:
            ra["ngoai"] += cac
            continue
        if ng > cuoi - dt.timedelta(days=30):
            ra["cuoi_ky"] += cac
            continue
        if (ng.year, ng.month) not in day_du:
            ra["thang_thieu"] += cac
            continue
        tu, den = ng - dt.timedelta(days=cho_truoc), ng + dt.timedelta(days=cho_sau)
        trong = [(i, g) for i, g in enumerate(chi) if tu <= g["ngay"] <= den and i not in dung]
        tong = sum(x["gt"] + x.get("thue", 0) for x in cac)
        ung = [tong] + [x["gt"] + x.get("thue", 0) for x in cac] if len(cac) > 1 else [tong]
        tim = next(((i, g) for a in ung for i, g in trong if abs(g["no"] - a) <= dung_sai), None)
        if tim:
            dung.add(tim[0])
            ra["khop"] += cac
            continue
        kw = tu_khoa(cac[0].get("ten"))
        dg_ten = [(i, g) for i, g in trong if kw and all(k in khong_dau(g["dg"]) for k in kw)]
        (ra["doi_tuong"] if dg_ten else ra["khong_thay"]).extend(cac)
    ra["tong"] = len(ds)
    return ra


def doi_tac(gd, ten_minh="", ky_han=45, muc=100_000_000):
    """Đối tác (tên sau 'From:' hoặc 'To:' trong diễn giải) vừa chuyển vào vừa nhận ra; cặp vào-ra cùng số tiền trong `ky_han` ngày.
    Trả (hai_chieu, cap_hoan)."""
    minh = set(tu_khoa(ten_minh, 3))

    def khoa(dg):
        m = re.search(r"(?:From|To):\s*(.+)$", dg, re.I)
        ten = m.group(1) if m else re.split(r"\s+(?:THANH TOAN|TT|TAM UNG|HOAN TRA)\b", khong_dau(dg))[0]
        kw = tu_khoa(ten, 2)
        return " ".join(kw), ten.strip()

    tong = collections.defaultdict(lambda: dict(vao=0.0, ra=0.0, n_vao=0, n_ra=0, ten=""))
    gdk = []
    for g in gd:
        if any(w in khong_dau(g["dg"]) for w in RUT_TM + NOP_TM + KHONG_PHAI_DOI_TAC):
            continue
        k, ten = khoa(g["dg"])
        if not k or len(set(k.split()) & minh) >= 2:  # chính công ty mình (chuyển nội bộ)
            continue
        t = tong[k]
        t["ten"] = t["ten"] or ten
        if g["co"] > 0:
            t["vao"] += g["co"]
            t["n_vao"] += 1
        if g["no"] > 0:
            t["ra"] += g["no"]
            t["n_ra"] += 1
        gdk.append((k, g))
    hai = [dict(khoa=k, ten=t["ten"], vao=t["vao"], ra=t["ra"], n_vao=t["n_vao"], n_ra=t["n_ra"]) for k, t in tong.items()
           if t["vao"] >= muc and t["ra"] >= muc]
    hai.sort(key=lambda t: -(t["vao"] + t["ra"]))
    cap = []
    for k, g in gdk:
        if g["no"] < muc:
            continue
        for k2, h in gdk:
            if k2 == k and h["co"] > 0 and abs(h["co"] - g["no"]) <= 1000 and abs((g["ngay"] - h["ngay"]).days) <= ky_han and h["ngay"] <= g["ngay"]:
                cap.append(dict(ten=tong[k]["ten"], so=g["no"], vao=h["ngay"], ra=g["ngay"]))
                break
    return hai, cap


def tien_mat(gd):
    """{năm: dict(rut, nop)} từ diễn giải rút, nộp tiền mặt."""
    ra = collections.defaultdict(lambda: dict(rut=0.0, nop=0.0))
    for g in gd:
        dg = khong_dau(g["dg"])
        if g["no"] > 0 and any(k in dg for k in RUT_TM):
            ra[g["ngay"].year]["rut"] += g["no"]
        if g["co"] > 0 and any(k in dg for k in NOP_TM):
            ra[g["ngay"].year]["nop"] += g["co"]
    return dict(ra)


def chuyen_tk(gd):
    """Giao dịch chuyển giữa các tài khoản (có thể còn tài khoản chưa cung cấp)."""
    return [g for g in gd if any(k in khong_dau(g["dg"]) for k in CHUYEN_TK)]


def phan_tich(d, hoa_don, nkc, tc, ten_minh=""):
    """Phân tích đủ cho một hồ sơ. None nếu hồ sơ không có sao kê. Lỗi đọc tệp ghi vào d.ghi_chu."""
    tep = []
    for y in d.ky:
        for p in d.h.tep("sao_ke", y, nhieu=True) or []:
            if p not in tep:
                tep.append(p)
    if not tep:
        return None
    gd, loi = gop(tep)
    for l in loi:
        d.ghi_chu.append("Sao kê không đọc được: " + l)
    if not gd:
        return None
    pv = pham_vi(gd)
    nguong = lambda ng: _nguong(tc, ng)
    kh = khop_hoa_don(hoa_don, gd, nguong)
    hai, cap = doi_tac(gd, ten_minh)
    thieu_nam = [y for y in d.ky if not any(a.year <= y <= b.year for a, b in pv.values())]
    return dict(gd=gd, tep=len(tep), tk=sorted(pv), pv=pv, khop=kh, lech=doi_chieu_so(gd, nkc), hai_chieu=hai, hoan=cap,
                tien_mat=tien_mat(gd), chuyen=chuyen_tk(gd), thieu_nam=thieu_nam)


def _nguong(tc, ngay):
    muc = 20_000_000
    for tu, v in tc.get("nguong_tien_mat", [["2025-07-01", 5_000_000]]):
        if ngay >= dt.date.fromisoformat(tu):
            muc = v
    return muc
