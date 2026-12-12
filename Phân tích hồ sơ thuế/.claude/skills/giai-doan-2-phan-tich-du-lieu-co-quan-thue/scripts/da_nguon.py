"""Thu nhập TNCN nhiều nơi: đọc tệp tra cứu của cơ quan thuế (mỗi dòng một cá nhân tại một cơ quan chi trả)
và đối chiếu với phụ lục 05-1, 05-2 trên quyết toán của người nộp thuế. Không có số liệu công ty nào ở đây.

Nguồn khai trong cau_hinh_ho_so.json: "tncn_da_nguon": "3. .../3.3*/{nam}.xlsx" (mỗi năm một tệp).
"""
import unicodedata

# tên cột trên tệp tra cứu -> khóa nội bộ (so khớp sau khi chuẩn hóa: chữ thường, bỏ khoảng trắng thừa)
COT = {
    # mẫu tra cứu cũ (các năm trước 2021)
    "thu nhập chịu thuế tncn": "tnct", "thuế tncn": "thue_kt", "mst cơ quan chi trả": "mst_ct",
    "tên cơ quan chi trả": "ten_ct", "ủy quyền quyết toán": "uq", "uỷ quyền quyết toán": "uq",
    "mst cá nhân": "mst", "tên cá nhân": "ten", "số cccd": "cccd", "nguồn dữ liệu": "nguon",
    "mst cq chi trả": "mst_ct", "tên mst cq chi trả": "ten_ct", "tên cqt quản lý của mst cq chi trả": "cqt_ct",
    "cá nhân uỷ quyền quyết toán thay": "uq", "cá nhân ủy quyền quyết toán thay": "uq",
    "tổng thu nhập chịu thuế": "tnct", "tổng số tiền giảm trừ gia cảnh": "gtgc", "bảo hiểm được trừ": "bh",
    "tổng số thuế tncn đã khấu trừ": "thue_kt", "tnct trong kỳ [20]": "tnct_tq", "số thuế còn pn [42]": "con_pn",
}
SO = ("tnct", "gtgc", "bh", "thue_kt", "tnct_tq", "con_pn")


def _chuan(s):
    return " ".join(unicodedata.normalize("NFC", str(s or "")).lower().split())


def _so(v):
    try:
        return float(str(v).replace(",", "")) if v not in (None, "") else 0.0
    except ValueError:
        return 0.0


def _ma(v):
    s = str(v or "").strip()
    return s[:-2] if s.endswith(".0") else s


def doc_tra_cuu(rows):
    """rows: các dòng của sheet (dòng đầu là tiêu đề). Trả [dict] theo khóa của COT; thiếu cột bắt buộc thì báo lỗi."""
    rows = list(rows)
    if not rows:
        return []
    vt = {}
    for i, h in enumerate(rows[0]):
        k = COT.get(_chuan(h))
        if k and k not in vt:
            vt[k] = i
    thieu = [k for k in ("mst", "ten", "mst_ct", "tnct") if k not in vt]
    if thieu:
        raise ValueError(f"Tệp tra cứu thu nhập nhiều nơi thiếu cột {thieu}")
    ra = []
    for r in rows[1:]:
        if not any(x not in (None, "") for x in r):
            continue
        x = {k: (r[i] if i < len(r) else None) for k, i in vt.items()}
        for k in ("mst", "cccd", "mst_ct"):
            x[k] = _ma(x.get(k))
        for k in SO:
            x[k] = _so(x.get(k))
        x["uq"] = str(x.get("uq") or "").strip().upper() in ("X", "CÓ", "1", "TRUE")
        x["nguon"] = "05-2" if "05-2" in str(x.get("nguon") or "") else "05-1" if "05-1" in str(x.get("nguon") or "") else str(x.get("nguon") or "")
        ra.append(x)
    return ra


def phan_tich(tra_cuu, bang_ke, mst_nnt):
    """Một năm. tra_cuu: kết quả doc_tra_cuu; bang_ke: [dict(ten, mst, cccd, tnct, uq)] từ phụ lục quyết toán của NNT.
    Trả dict(nguoi=[...] người có thu nhập nơi khác, sai_lech=[...] dòng bảng kê sai lệch với tra cứu, tom=...)."""
    theo = {}
    for x in tra_cuu:
        theo.setdefault(x["mst"], []).append(x)
    nguoi = []
    for m, ds in theo.items():
        nnt = [x for x in ds if x["mst_ct"] == mst_nnt]
        khac = [x for x in ds if x["mst_ct"] != mst_nnt]
        if not nnt or not khac:
            continue
        dau = []
        if any(x["uq"] for x in nnt) and any(x["nguon"] == "05-1" for x in khac):
            dau.append("Ủy quyền quyết toán thay nhưng có HĐLĐ (05-1) nơi khác")
        tn_nnt, tn_khac = sum(x["tnct"] for x in nnt), sum(x["tnct"] for x in khac)
        if tn_khac > tn_nnt:
            dau.append("Thu nhập nơi khác lớn hơn tại công ty")
        con = max(x["con_pn"] for x in ds)
        if con > 0:
            dau.append("Còn thuế phải nộp khi cộng thu nhập toàn quốc [42]")
        nguoi.append(dict(mst=m, ten=nnt[0]["ten"], cccd=nnt[0].get("cccd") or next((x["cccd"] for x in ds if x.get("cccd")), ""),
                          tnct_nnt=tn_nnt, tnct_khac=tn_khac, so_noi_khac=len({x["mst_ct"] for x in khac}),
                          noi_khac="; ".join(f"{x.get('ten_ct') or ''} ({x['mst_ct']}, {x['nguon']})" for x in khac),
                          mst_khac="; ".join(sorted({x["mst_ct"] for x in khac})), cqt_khac="; ".join(sorted({str(x.get("cqt_ct") or "") for x in khac} - {""})),
                          gtgc=sum(x["gtgc"] for x in ds), bh=sum(x["bh"] for x in ds), thue_kt=sum(x["thue_kt"] for x in ds),
                          tnct_tq=max(x["tnct_tq"] for x in ds), con_pn=con, uq=any(x["uq"] for x in nnt), dau_hieu="; ".join(dau)))
    nguoi.sort(key=lambda x: -x["tnct_khac"])
    tai_nnt = {m: ds for m, ds in theo.items() if any(x["mst_ct"] == mst_nnt for x in ds)}
    sai_lech = doi_bang_ke(bang_ke, tai_nnt)
    tom = dict(so_tra_cuu=len(tai_nnt), so_bang_ke=len(bang_ke), nhieu_noi=len(nguoi),
               uq_sai=sum(1 for x in nguoi if "Ủy quyền" in x["dau_hieu"]),
               khac_lon_hon=sum(1 for x in nguoi if "lớn hơn" in x["dau_hieu"]), con_pn=sum(1 for x in nguoi if x["con_pn"] > 0),
               tnct_khac=sum(x["tnct_khac"] for x in nguoi),
               khong_thay=sum(1 for x in sai_lech if x["loai"] == "khong_thay"), sai_ten=sum(1 for x in sai_lech if x["loai"] == "sai_ten"),
               trung_ma=sum(1 for x in sai_lech if x["loai"] == "trung_ma"), sai_ma=sum(1 for x in sai_lech if x["loai"] == "sai_ma"), tnct_sai_lech=sum(x["tnct"] for x in sai_lech),
               tnct_nnt_tra_cuu=sum(x["tnct"] for ds in tai_nnt.values() for x in ds if x["mst_ct"] == mst_nnt))
    return dict(nguoi=nguoi, sai_lech=sai_lech, tom=tom)


def ten_khop(a, b):
    """'khop' nếu giống nhau sau khi bỏ dấu, ký tự lạ; 'gan' nếu tên này chứa trọn tên kia (thiếu tên đệm); '' nếu khác."""
    def chuan(s):
        s = unicodedata.normalize("NFD", str(s or "").replace("đ", "d").replace("Đ", "D"))
        s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
        return [t for t in "".join(c if c.isalnum() or c.isspace() else " " if c in ".,-" else "" for c in s).split() if t]
    x, y = chuan(a), chuan(b)
    if not x or not y:
        return ""
    if "".join(x) == "".join(y):
        return "khop"
    ngan, dai = (x, y) if len(x) <= len(y) else (y, x)
    if len(ngan) >= 2 and ngan[0] == dai[0] and ngan[-1] == dai[-1] and set(ngan) <= set(dai):
        return "gan"
    return ""


def doi_bang_ke(bang_ke, tai_nnt):
    """So từng người trên bảng kê quyết toán với người có thu nhập tại NNT theo tra cứu (theo MST, CCCD rồi họ tên).
    Trả các dòng sai lệch: loai = sai_ten (mã thuộc người khác), trung_ma (một mã ghi cho nhiều người), khong_thay."""
    cccd = {x["cccd"]: m for m, ds in tai_nnt.items() for x in ds if x.get("cccd")}
    ten_tc = {m: ds[0]["ten"] for m, ds in tai_nnt.items()}
    dem = {}
    for b in bang_ke:
        if b.get("mst"):
            dem[b["mst"]] = dem.get(b["mst"], 0) + 1
    ra = []
    for b in bang_ke:
        ma = [b.get("mst") or "", b.get("cccd") or ""]
        m = next((k for k in ma if k in tai_nnt), None) or next((cccd[k] for k in ma if k in cccd), None)
        dong = dict(b, ten_tc="", mst_tc="", cccd_tc="")
        if m:
            dong.update(ten_tc=ten_tc[m], mst_tc=m, cccd_tc=next((x["cccd"] for x in tai_nnt[m] if x.get("cccd")), ""))
            if not ten_khop(b["ten"], ten_tc[m]):
                ra.append(dict(dong, loai="sai_ten", noi_dung=f"MST/CCCD trên bảng kê là của người khác theo tra cứu: {ten_tc[m]} ({m})"))
                continue
            if dem.get(b.get("mst") or "", 0) > 1:
                ra.append(dict(dong, loai="trung_ma", noi_dung=f"MST {b['mst']} ghi cho {dem[b['mst']]} người trên cùng bảng kê"))
            continue
        theo_ten = [k for k, t in ten_tc.items() if ten_khop(b["ten"], t) == "khop"]
        if len(theo_ten) == 1:
            k = theo_ten[0]
            ra.append(dict(dong, ten_tc=ten_tc[k], mst_tc=k, loai="sai_ma", noi_dung="Khớp theo họ tên, MST/CCCD trên bảng kê khác tra cứu"))
        elif dem.get(b.get("mst") or "", 0) > 1:
            ra.append(dict(dong, loai="trung_ma", noi_dung=f"MST {b['mst']} ghi cho {dem[b['mst']]} người trên cùng bảng kê; không thấy trong tra cứu"))
        else:
            ra.append(dict(dong, loai="khong_thay", noi_dung="Không thấy trong tra cứu theo MST, CCCD, họ tên"))
    return ra
