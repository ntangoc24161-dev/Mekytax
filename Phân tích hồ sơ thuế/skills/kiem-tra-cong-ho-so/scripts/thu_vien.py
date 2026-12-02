"""Đọc tệp gốc của hồ sơ thuế và ghép dữ liệu. Chỉ đọc, không sửa tệp nguồn.

Các quy tắc ở đây rút từ lỗi thật của hồ sơ đầu tiên:
- chỉ loại hóa đơn đã bị thay thế (mã 4) và đã hủy (mã 6);
- hóa đơn bán hàng không có giá chưa thuế thì lấy tổng thanh toán;
- công ty hay ghi nhầm số hóa đơn: cùng MST, cùng tiền, ngày lệch tối đa 5 ngày vẫn là một hóa đơn;
- dòng cộng của phần mềm không phải dòng dữ liệu.
"""
import datetime as dt
import re
import unicodedata
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
import xlrd


# ---------------------------------------------------------------- kiểu dữ liệu
def so_tien(v):
    """Nhận số hoặc chuỗi kiểu Việt (1.234.567,5) và kiểu Anh (1,234,567.5)."""
    if v in (None, ""):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("\xa0", "").replace(" ", "")
    am = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    elif re.fullmatch(r"-?\d+,\d+", s):
        s = s.replace(",", ".")
    try:
        x = float(s)
    except ValueError:
        return 0.0
    return -x if am else x


def la_so(v):
    return isinstance(v, (int, float)) or (v not in (None, "") and re.fullmatch(r"\(?-?[\d.,\s]+\)?", str(v).strip()) is not None)


def ngay(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v or "").strip()[:10]
    for f in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def chu(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str("" if v is None else v).strip()


def chuan(s):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", str("" if s is None else s))).strip().lower()


def mst(v):
    return re.sub(r"\D", "", chu(v))


def so_hd(v):
    return re.sub(r"\D", "", chu(v)).lstrip("0")


def ten_chuan(s):
    s = unicodedata.normalize("NFC", str(s or "")).upper()
    for a, b in (("TRÁCH NHIỆM HỮU HẠN", "TNHH"), ("MỘT THÀNH VIÊN", "MTV"), ("CỔ PHẦN", "CP"), ("THƯƠNG MẠI", "TM"), ("DỊCH VỤ", "DV")):
        s = s.replace(a, b)
    return re.sub(r"[\W_]+", "", s)


# ---------------------------------------------------------------- tệp
def tim(goc, mau, nhieu=False):
    """Tìm theo mẫu glob tương đối, không phân biệt hoa thường."""
    parts = mau.replace("\\", "/").split("/")
    cur = [Path(goc)]
    for part in parts:
        rx = re.compile("^" + ".*".join(re.escape(x) for x in chuan(part).split("*")) + "$")
        cur = [c for d in cur if d.is_dir() for c in sorted(d.iterdir()) if rx.match(chuan(c.name))]
    cur = [c for c in cur if c.is_file() and not c.name.startswith("~$")]
    if nhieu:
        return cur
    if len(cur) > 1:
        raise ValueError(f"Mẫu '{mau}' khớp nhiều tệp: {[c.name for c in cur]}")
    return cur[0] if cur else None


def cac_sheet(p):
    if p.suffix.lower() == ".xls":
        return [(s.name, [s.row_values(i) for i in range(s.nrows)]) for s in xlrd.open_workbook(str(p)).sheets()]
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    try:
        return [(ws.title, [["" if v is None else v for v in r] for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    finally:
        wb.close()  # chế độ chỉ đọc giữ khóa tệp nguồn nếu không đóng


def cot(dong, *ten):
    """Vị trí cột đầu tiên có tiêu đề bắt đầu bằng một trong các tên."""
    for t in ten:
        for i, c in enumerate(dong):
            if chuan(c).startswith(chuan(t)):
                return i
    return None


def dong_tieu_de(rows, ten, trong=30):
    return next(i for i, r in enumerate(rows[:trong]) if any(chuan(c) == chuan(ten) for c in r))


def tag(e):
    return e.tag.split("}")[-1]


# ---------------------------------------------------------------- hóa đơn điện tử
def hoa_don_bi_loai(trang_thai):
    s = chuan(chu(trang_thai))
    return s in ("4", "6") or any(k in s for k in ("đã bị thay thế", "đã bị hủy", "đã bị huỷ", "đã bị xóa", "đã bị xoá"))


def gia_tri_hoa_don(chua_thue, tong_thanh_toan):
    """Trả (giá trị, cờ). Hóa đơn bán hàng không tách thuế thì lấy tổng thanh toán."""
    if chua_thue not in (None, ""):
        return so_tien(chua_thue), None
    if so_tien(tong_thanh_toan):
        return so_tien(tong_thanh_toan), "lấy tổng thanh toán"
    return 0.0, "không có giá trị"


def doc_hddt(p, ky, ban_ra=False):
    rows = cac_sheet(p)[0][1]
    h = dong_tieu_de(rows, "Số hóa đơn")
    H = rows[h]
    c = dict(kh=cot(H, "Ký hiệu HĐ"), so=cot(H, "Số hóa đơn"), ngay=cot(H, "Ngày lập"),
             mst=cot(H, "MST người mua" if ban_ra else "MST người bán"), ten=cot(H, "Tên người mua" if ban_ra else "Tên người bán"),
             gt=cot(H, "Tiền chưa thuế", "Tổng tiền chưa thuế"), thue=cot(H, "Tiền thuế"), tt=cot(H, "Tổng thanh toán", "Tổng tiền thanh toán"),
             stt=cot(H, "Tình trạng", "Trạng thái"))
    thieu = [k for k in ("so", "ngay", "mst", "gt", "stt") if c[k] is None]
    if thieu:
        raise ValueError(f"{p.name}: không thấy cột {thieu}")
    out, loai = [], 0
    for r in rows[h + 1:]:
        d = ngay(r[c["ngay"]])
        if not d or d.year not in ky:
            continue
        if hoa_don_bi_loai(r[c["stt"]]):
            loai += 1
            continue
        gt, co = gia_tri_hoa_don(r[c["gt"]], r[c["tt"]] if c["tt"] is not None else None)
        out.append(dict(ngay=d, so=so_hd(r[c["so"]]), kh=chu(r[c["kh"]]) if c["kh"] is not None else "", mst=mst(r[c["mst"]]),
                        ten=chu(r[c["ten"]]) if c["ten"] is not None else "", gt=gt, co=co,
                        thue=so_tien(r[c["thue"]]) if c["thue"] is not None else 0.0))
    return out, loai


# ---------------------------------------------------------------- bảng kê, sổ mua
def _bang_ke_phang(p, rows, ky):
    """Sheet "Bangke" phẳng (Số, Ngày, Tên, Mst, Tên vt, Tiền, Thuế); đối chiếu với dòng tổng của chính nó."""
    H = rows[0]
    c = {k: next((i for i, x in enumerate(H) if chuan(x) == v), None)
         for k, v in dict(so="số", ngay="ngày", ten="tên", mst="mst", hang="tên vt", gt="tiền", thue="thuế").items()}
    thieu = [k for k, v in c.items() if v is None]
    if thieu:
        raise ValueError(f"{p.name}: sheet Bangke thiếu cột {thieu}")
    out, tong, cong_het = [], None, 0.0
    for r in rows[1:]:
        if chuan(r[0]).startswith("tổng cộng"):
            tong = so_tien(r[c["gt"]])
            continue
        d = ngay(r[c["ngay"]])
        if d:
            cong_het += so_tien(r[c["gt"]])
            if d.year in ky:
                out.append(dict(ngay=d, so=so_hd(r[c["so"]]), mst=mst(r[c["mst"]]), gt=so_tien(r[c["gt"]]), thue=so_tien(r[c["thue"]]),
                                ten=chu(r[c["ten"]]), hang=chu(r[c["hang"]])))
    if tong is not None and abs(cong_het - tong) > 5:
        raise ValueError(f"{p.name}: cộng dòng {cong_het:,.0f} khác dòng tổng {tong:,.0f}")
    return out


def doc_bang_ke(paths, ky, ban_ra=False):
    out, khop_sheet = [], False
    for p in paths:
        sheets = cac_sheet(p)
        theo_ten = {chuan(t): rows for t, rows in sheets}
        if "bangke" in theo_ten and ({"vatvao", "vatra"} & set(theo_ten)):
            if ("vatra" if ban_ra else "vatvao") in theo_ten:
                khop_sheet = True
                out += _bang_ke_phang(p, theo_ten["bangke"], ky)
            continue
        for ten, rows in sheets:
            t = chuan(ten)
            la_ban = "bán ra" in t or "ban ra" in t
            la_mua = "mua" in t or "mau vào" in t
            if (ban_ra and not la_ban) or (not ban_ra and not (la_mua and not t.startswith("bán"))):
                continue
            khop_sheet = True
            h = dong_tieu_de(rows, "Số hóa đơn")
            H = rows[h]
            js, jd, jm = cot(H, "Số hóa đơn"), cot(H, "Ngày hóa đơn"), cot(H, "Mã số thuế")
            jg, jt = cot(H, "Giá trị HHDV", "Doanh số", "Giá trị"), cot(H, "Thuế GTGT")
            for r in rows[h + 1:]:
                d = ngay(r[jd])
                if d and d.year in ky:
                    out.append(dict(ngay=d, so=so_hd(r[js]), mst=mst(r[jm]), gt=so_tien(r[jg]), thue=so_tien(r[jt])))
    if paths and not khop_sheet:
        raise ValueError(f"Không nhận ra sheet bảng kê {'bán ra' if ban_ra else 'mua vào'} trong: {[p.name for p in paths]}")
    return out


def doc_so_mua(p):
    rows = cac_sheet(p)[0][1]
    h = next(i for i, r in enumerate(rows[:30]) if any(chuan(c) == "mã hàng" for c in r))
    H = rows[h]
    c = {k: cot(H, v) for k, v in dict(ngay="Ngày hạch toán", ct="Số chứng từ", so="Số hóa đơn", mst="Mã số thuế", ma="Mã hàng",
                                       gt="Giá trị mua", ck="Chiết khấu", tra="Giá trị trả lại").items()}
    out, tong = [], None
    for r in rows[h + 1:]:
        if chuan(r[0]).startswith("số dòng"):
            nums = [so_tien(x) for x in r[1:] if x not in (None, "") and la_so(x)]
            tong = nums[1] if len(nums) > 1 else None
            continue
        d = ngay(r[c["ngay"]]) if len(r) > c["gt"] else None
        if d:
            out.append(dict(ngay=d, ct=chu(r[c["ct"]]), so=so_hd(r[c["so"]]), mst=mst(r[c["mst"]]), ma=chu(r[c["ma"]]),
                            gt=so_tien(r[c["gt"]]), ck=so_tien(r[c["ck"]]), tra=so_tien(r[c["tra"]])))
    return out, tong


# ---------------------------------------------------------------- sổ cái, kho, công nợ
def doc_so_cai(p):
    """{tài khoản: {dk, ck, cs}} với mỗi giá trị là (Nợ, Có)."""
    rows = cac_sheet(p)[0][1]
    h = next(i for i, r in enumerate(rows[:30]) if any(chuan(c) == "diễn giải" for c in r))
    sub = rows[h + 1]
    c_no = next(i for i, c in enumerate(sub) if chuan(c) == "nợ")
    c_co = next(i for i, c in enumerate(sub) if chuan(c) == "có")
    out, cur = {}, None
    for r in rows[h + 2:]:
        if chuan(r[0]).startswith("tài khoản"):
            cur = next((m.group(1) for m in (re.match(r"\s*(\d+)\s*-", str(x)) for x in r[1:]) if m), None)
            if cur:
                out[cur] = dict(dk=None, ck=None, cs=None)
            continue
        if not cur:
            continue
        lab = next((chuan(x) for x in r[:12] if chuan(x).startswith("- ")), "")
        for key, pre in (("dk", "- số dư đầu kỳ"), ("ck", "- số dư cuối kỳ"), ("cs", "- cộng số phát sinh")):
            if lab.startswith(pre):
                out[cur][key] = (so_tien(r[c_no]), so_tien(r[c_co]))
    return out


def doc_so_chi_tiet(p, tk):
    """Sổ chi tiết một tài khoản (Số dư đầu, Cộng phát sinh, Số dư cuối; cột Phát sinh và Số dư tách Nợ, Có). Trả dạng như doc_so_cai."""
    rows = cac_sheet(p)[0][1]
    if not any(re.search(rf"tài khoản {tk}(?!\d)", chuan(x)) for r in rows[:10] for x in r):
        raise ValueError(f"{p.name}: không phải sổ tài khoản {tk}")
    h = next(i for i, r in enumerate(rows[:20]) if any(chuan(c) == "diễn giải" for c in r))
    H = rows[h]
    c_ps, c_du = cot(H, "Phát sinh"), cot(H, "Số dư")
    ra = dict(dk=None, ck=None, cs=None)
    for r in rows[h + 2:]:
        nhan = next((chuan(x) for x in r[:5] if chuan(x).startswith(("số dư đầu", "cộng phát sinh", "số dư cuối"))), "")
        if not nhan:
            continue
        ps = (so_tien(r[c_ps]), so_tien(r[c_ps + 1]))
        du = (so_tien(r[c_du]), so_tien(r[c_du + 1]) if c_du + 1 < len(r) else 0.0)
        if nhan.startswith("cộng phát sinh"):
            ra["cs"] = ps
        else:
            key = "dk" if nhan.startswith("số dư đầu") else "ck"
            ra[key] = ra[key] or (du if any(du) else ps)
    if ra["cs"] is None:
        raise ValueError(f"{p.name}: không thấy dòng cộng phát sinh")
    ra["dk"] = ra["dk"] or (0.0, 0.0)
    return {tk: ra}


def doc_ton_kho(p):
    """Trả (mặt hàng, dòng tổng). Mỗi dòng 8 số: ĐK, Nhập, Xuất, CK, mỗi nhóm (lượng, tiền)."""
    rows = cac_sheet(p)[0][1]
    h = next((i for i, r in enumerate(rows[:30]) if cot(r, "Mã hàng", "Mã vt") is not None), None)
    if h is None:
        raise ValueError(f"{p.name}: không thấy cột Mã hàng hoặc Mã vt")
    H = rows[h]
    c_ma = cot(H, "Mã hàng", "Mã vt")
    if chuan(H[c_ma]).startswith("mã vt"):
        dau = [cot(H, lab) for lab in ("Đầu kỳ", "Nhập", "Xuất", "Cuối kỳ")]
        items, tong = [], None
        for r in rows[h + 2:]:
            ma = chu(r[c_ma])
            if not ma:
                continue
            nums = [so_tien(r[s + k]) if s + k < len(r) else 0.0 for s in dau for k in (0, 1)]
            if chuan(ma).startswith("tổng cộng"):
                tong = nums
            elif len(ma) <= 3 and chuan(r[c_ma + 1]) == "hàng hóa":  # dòng nhóm gốc lặp lại tổng, không phải mặt hàng
                tong = tong or nums
            else:
                items.append(dict(ma=ma, so=nums))
        if not items:
            raise ValueError(f"{p.name}: không đọc được mặt hàng nào")
        return items, tong
    starts = sorted(cot(H, lab) for lab in ("Đầu kỳ", "Nhập kho", "Xuất kho", "Cuối kỳ"))
    ends = starts[1:] + [10 ** 6]
    items, tong = [], None
    for r in rows[h + 1:]:
        if sum(la_so(x) for x in r[starts[0]:]) < 4:
            continue
        nums = []
        for s, e in zip(starts, ends):
            v = ([x for x in r[s:min(e, len(r))] if la_so(x)] + [0, 0])[:2]
            nums += [so_tien(v[0]), so_tien(v[1])]
        if any(chuan(x).startswith(("tên kho", "cộng nhóm", "tổng cộng", "số dòng")) for x in r[:3]):
            tong = nums
        elif chu(r[c_ma]):
            items.append(dict(ma=chu(r[c_ma]), so=nums))
    return items, tong


def doc_cong_no(p, tk):
    """Bảng tổng hợp công nợ: mỗi đối tượng 6 số (ĐK Nợ, ĐK Có, PS Nợ, PS Có, CK Nợ, CK Có)."""
    rows = [r for _, rs in cac_sheet(p) for r in rs]
    out, tong = [], None
    h = next((i for i, r in enumerate(rows[:20]) if r and chuan(r[0]) == "mã đt"), None)
    if h is not None:
        if not any(f"tài khoản {tk}" in chuan(x) for r in rows[:h] for x in r):
            raise ValueError(f"{p.name}: tiêu đề không phải tài khoản {tk}")
        H = rows[h]
        cot_so = [cot(H, lab) + k for lab in ("Đầu kỳ", "Phát sinh", "Cuối kỳ") for k in (0, 1)]
        for r in rows[h + 2:]:
            so = [so_tien(r[j]) if j < len(r) else 0.0 for j in cot_so]
            if len(r) > 1 and chuan(r[1]).startswith("tổng cộng"):
                tong = so
            elif r and chu(r[0]) and any(so):
                out.append(dict(ma=chu(r[0]), ten=chu(r[1]), so=so))
        if not out:
            raise ValueError(f"{p.name}: không đọc được đối tượng nào")
        return out, tong
    for r in rows:
        v = [x for x in r if x not in (None, "")]
        if len(v) == 9 and chu(v[2]).split(".")[0] == tk:
            out.append(dict(ma=chu(v[0]), ten=chu(v[1]), so=[so_tien(x) for x in v[3:]]))
        elif len(v) == 7 and chuan(v[0]).startswith(("tổng", "số dòng")):
            tong = [so_tien(x) for x in v[1:]]
    return out, tong


# ---------------------------------------------------------------- XML
def doc_bctc(p, ma=("131", "132", "140", "311", "312")):
    out = {}
    for e in ET.parse(p).getroot().iter():
        if tag(e) == "SoCuoiNam":
            for c in e:
                m = tag(c)[2:]
                if m in ma:
                    out.setdefault(m, so_tien(c.text))
    return out


def doc_to_khai_gtgt(paths):
    """{(năm, quý): lá XML của bản có số lần bổ sung cao nhất}."""
    best = {}
    for p in paths:
        leaf = {}
        for e in ET.parse(p).getroot().iter():
            if len(e) == 0:
                leaf.setdefault(tag(e), (e.text or "").strip())
        m = re.fullmatch(r"([1-4])/(\d{4})", leaf.get("kyKKhai", ""))
        if not m or "ct23" not in leaf or "ct34" not in leaf:
            continue
        key, lan = (int(m.group(2)), int(m.group(1))), int(leaf.get("soLan") or 0)
        if key not in best or lan > best[key][0]:
            best[key] = (lan, leaf)
    return {k: v[1] for k, v in best.items()}


# ---------------------------------------------------------------- ghép
def gop_theo_hoa_don(dong):
    """Bảng kê ghi mỗi mặt hàng hoặc thuế suất một dòng: gộp theo số, MST, ngày. Dòng không có số thì giữ riêng."""
    gop, le = {}, []
    for x in dong:
        if not x["so"]:
            le.append(dict(x))
            continue
        key = (x["so"], x["mst"], x["ngay"])
        if key in gop:
            gop[key]["gt"] += x["gt"]
            gop[key]["thue"] = gop[key].get("thue", 0) + x.get("thue", 0)
        else:
            gop[key] = dict(x)
    return list(gop.values()) + le


def ghep_hoa_don(hddt, bang_ke, nguong=1000, ngay_lech=5):
    """Ghép một-một sau khi gộp bảng kê theo hóa đơn. Trả dict: khop, lech_tien, ghi_nham_so, chi_bang_ke, chi_hddt."""
    bang_ke = gop_theo_hoa_don(bang_ke)
    dung = [False] * len(hddt)
    ket = dict(khop=[], lech_tien=[], ghi_nham_so=[], chi_bang_ke=[], chi_hddt=[])
    theo_khoa, theo_ngay, theo_mst = defaultdict(list), defaultdict(list), defaultdict(list)
    for i, x in enumerate(hddt):
        theo_khoa[(x["so"], x["mst"])].append(i)
        theo_ngay[(x["ngay"], round(x["gt"]))].append(i)
        theo_mst[x["mst"]].append(i)

    con = []
    for b in bang_ke:  # vòng 1: cùng số và MST, ưu tiên cùng tiền
        ung = [i for i in theo_khoa.get((b["so"], b["mst"]), []) if not dung[i]]
        if not ung:
            con.append(b)
            continue
        i = min(ung, key=lambda j: abs(hddt[j]["gt"] - b["gt"]))
        dung[i] = True
        ket["khop" if abs(hddt[i]["gt"] - b["gt"]) <= nguong else "lech_tien"].append((b, hddt[i]))
    con2 = []
    for b in con:  # vòng 2: cùng ngày, cùng tiền, trùng số hoặc trùng MST
        i = next((j for j in theo_ngay.get((b["ngay"], round(b["gt"])), [])
                  if not dung[j] and (hddt[j]["so"] == b["so"] or hddt[j]["mst"] == b["mst"])), None)
        if i is None:
            con2.append(b)
        else:
            dung[i] = True
            ket["khop"].append((b, hddt[i]))
    for b in con2:  # vòng 3: ghi nhầm số hoặc ngày
        i = next((j for j in theo_mst.get(b["mst"], [])
                  if not dung[j] and b["mst"] and abs(b["gt"]) > nguong and abs(hddt[j]["gt"] - b["gt"]) <= nguong
                  and abs((hddt[j]["ngay"] - b["ngay"]).days) <= ngay_lech), None)
        if i is None:
            ket["chi_bang_ke"].append(b)
        else:
            dung[i] = True
            ket["ghi_nham_so"].append((b, hddt[i]))
    ket["chi_hddt"] = [x for i, x in enumerate(hddt) if not dung[i]]
    return ket


def ghep_doi_tuong(ma, ten, hoa_don, bi_danh=None):
    """Tìm hóa đơn của một đối tượng trên bảng công nợ: bí danh, MST, tên, rồi đuôi MST."""
    bi_danh = bi_danh or {}
    if ma in bi_danh:
        return [x for x in hoa_don if x["mst"] == bi_danh[ma]]
    so = mst(ma)
    hit = [x for x in hoa_don if x["mst"] and (x["mst"] == so or ten_chuan(x["ten"]) == ten_chuan(ten))]
    if not hit and len(so) >= 5 and re.fullmatch(r"[\d-]+", ma):
        hit = [x for x in hoa_don if x["mst"].endswith(so)]
    return hit
