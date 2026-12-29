"""Đọc tệp gốc của hồ sơ thuế và ghép dữ liệu. Chỉ đọc, không sửa tệp nguồn.

Các quy tắc ở đây rút từ lỗi thật của hồ sơ đầu tiên:
- chỉ loại hóa đơn đã bị thay thế (mã 4) và đã hủy (mã 6);
- hóa đơn bán hàng không có giá chưa thuế thì lấy tổng thanh toán;
- công ty hay ghi nhầm số hóa đơn: cùng MST, cùng tiền, ngày lệch tối đa 5 ngày vẫn là một hóa đơn;
- dòng cộng của phần mềm không phải dòng dữ liệu.
"""
import datetime as dt
import os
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
    return vni_unicode(str("" if v is None else v).strip())


_VNI_PAIRS = [
    ("aá", "ấ"), ("aà", "ầ"), ("aå", "ẩ"), ("aã", "ẫ"), ("aä", "ậ"), ("aâ", "â"),
    ("aé", "ắ"), ("aè", "ằ"), ("aú", "ẳ"), ("aü", "ẵ"), ("aë", "ặ"), ("aê", "ă"),
    ("aù", "á"), ("aø", "à"), ("aû", "ả"), ("aõ", "ã"), ("aï", "ạ"),
    ("eá", "ế"), ("eà", "ề"), ("eå", "ể"), ("eã", "ễ"), ("eä", "ệ"), ("eâ", "ê"),
    ("eù", "é"), ("eø", "è"), ("eû", "ẻ"), ("eõ", "ẽ"), ("eï", "ẹ"),
    ("oá", "ố"), ("oà", "ồ"), ("oå", "ổ"), ("oã", "ỗ"), ("oä", "ộ"), ("oâ", "ô"),
    ("où", "ó"), ("oø", "ò"), ("oû", "ỏ"), ("oõ", "õ"), ("oï", "ọ"),
    ("ôù", "ớ"), ("ôø", "ờ"), ("ôû", "ở"), ("ôõ", "ỡ"), ("ôï", "ợ"),
    ("uù", "ú"), ("uø", "ù"), ("uû", "ủ"), ("uõ", "ũ"), ("uï", "ụ"),
    ("öù", "ứ"), ("öø", "ừ"), ("öû", "ử"), ("öõ", "ữ"), ("öï", "ự"),
    ("yù", "ý"), ("yø", "ỳ"), ("yû", "ỷ"), ("yõ", "ỹ"), ("yï", "ỵ"),
]
_VNI_TBL = {}
for _k, _v in _VNI_PAIRS:
    _VNI_TBL[_k] = _v
    _VNI_TBL[_k.upper()] = _v.upper()
    _VNI_TBL[_k[0].upper() + _k[1]] = _v.upper()
for _k, _v in [("ñ", "đ"), ("Ñ", "Đ"), ("ö", "ư"), ("Ö", "Ư"), ("ô", "ơ"), ("Ô", "Ơ"),
               ("æ", "ỉ"), ("Æ", "Ỉ"), ("ò", "ị"), ("Ò", "Ị"), ("ó", "ĩ"), ("Ó", "Ĩ")]:
    _VNI_TBL[_k] = _v
_RX_VNI = re.compile("|".join(re.escape(k) for k in sorted(_VNI_TBL, key=len, reverse=True)))
_VNI_TRIG = re.compile(
    r"(?:[aAeEoOuUyY][ùøûõïáàåãäéèúüëâêÙØÛÕÏÁÀÅÃÄÉÈÚÜËÂÊ]|[ôöÔÖ][ùøûõïÙØÛÕÏ]|[ñÑöÖæÆ])"
)


def vni_unicode(text):
    if not isinstance(text, str) or not _VNI_TRIG.search(text):
        return text
    return _RX_VNI.sub(lambda x: _VNI_TBL[x.group(0)], text)


def chuan(s):
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", vni_unicode(str("" if s is None else s)))).strip().lower()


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
TEP_HONG = []  # tệp XML toàn byte 0 (Drive chưa đồng bộ hoặc hỏng): bỏ qua, ghi tên để báo cáo


def tep_hong(p):
    if p.suffix.lower() != ".xml":
        return False
    with open(p, "rb") as f:
        dau = f.read(64)
    if dau and not dau.strip(b"\x00"):
        if p.name not in TEP_HONG:
            TEP_HONG.append(p.name)
        return True
    return False


def tim(goc, mau, nhieu=False):
    """Tìm theo mẫu glob tương đối, không phân biệt hoa thường."""
    parts = mau.replace("\\", "/").split("/")
    cur = [Path(goc)]
    for part in parts:
        rx = re.compile("^" + ".*".join(re.escape(x) for x in chuan(part).split("*")) + "$")
        cur = [c for d in cur if d.is_dir() for c in sorted(d.iterdir()) if rx.match(chuan(c.name))]
    cur = [c for c in cur if c.is_file() and not c.name.startswith("~$") and not tep_hong(c)]
    if nhieu:
        return cur
    if len(cur) > 1:
        raise ValueError(f"Mẫu '{mau}' khớp nhiều tệp: {[c.name for c in cur]}")
    return cur[0] if cur else None


def duong_doc(p):
    """Windows: thêm \\\\?\\ khi đường dẫn tuyệt đối dài, để mở tệp trên ổ đồng bộ (MAX_PATH 260)."""
    s = os.fspath(p)
    if os.name != "nt" or s.startswith("\\\\?\\"):
        return s
    if not os.path.isabs(s):
        s = os.path.abspath(s)
    if len(s) < 240:
        return s
    if s.startswith("\\\\"):
        return "\\\\?\\UNC\\" + s[2:]
    return "\\\\?\\" + s


def cac_sheet(p):
    mo = duong_doc(p)
    if Path(p).suffix.lower() == ".xls":
        return [(s.name, [s.row_values(i) for i in range(s.nrows)]) for s in xlrd.open_workbook(mo).sheets()]
    wb = openpyxl.load_workbook(mo, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:  # tệp kết xuất khai sai kích thước (1x1) sẽ đọc ra rỗng nếu không đặt lại
            if ws.max_row in (None, 1) and ws.max_column in (None, 1):
                ws.reset_dimensions()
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
    sheets = cac_sheet(p)
    can = ("bán ra", "ban ra") if ban_ra else ("mua vào", "mua vao")  # một tệp gồm cả hai chiều: chọn sheet theo tên
    rows = next((r for t, r in sheets if len(sheets) > 1 and chuan(t) in can), sheets[0][1])
    h = dong_tieu_de(rows, "Số hóa đơn")
    H = rows[h]
    c = dict(kh=cot(H, "Ký hiệu HĐ", "Ký hiệu hóa đơn"), so=cot(H, "Số hóa đơn"), ngay=cot(H, "Ngày lập"),
             mst=cot(H, "MST người mua" if ban_ra else "MST người bán"), ten=cot(H, "Tên người mua" if ban_ra else "Tên người bán"),
             gt=cot(H, "Tiền chưa thuế", "Tổng tiền chưa thuế"), thue=cot(H, "Tiền thuế", "Tổng tiền thuế"), tt=cot(H, "Tổng thanh toán", "Tổng tiền thanh toán"),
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


def _bang_ke_chuan_hoa(p, rows, ky):
    h = next(i for i, r in enumerate(rows[:10]) if any(chuan(c) == "so_hd" for c in r))
    H = [chuan(x) for x in rows[h]]
    c = {k: (H.index(v) if v in H else None) for k, v in dict(so="so_hd", ngay="ngay_hd", mst="mst_goc", gt="gt_chua_thue", thue="thue_gtgt",
                                                             ten="ten_doitac", hang="mat_hang").items()}
    thieu = [k for k, v in c.items() if v is None]
    if thieu:
        raise ValueError(f"{p.name}: bảng kê chuẩn hóa thiếu cột {thieu}")
    out = []
    for r in rows[h + 1:]:
        d = ngay(r[c["ngay"]])
        if d and d.year in ky:
            out.append(dict(ngay=d, so=so_hd(r[c["so"]]), mst=mst(r[c["mst"]]), gt=so_tien(r[c["gt"]]), thue=so_tien(r[c["thue"]]),
                            ten=chu(r[c["ten"]]), hang=chu(r[c["hang"]])))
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
        phang = {chuan(t): rows for t, rows in sheets if chuan(t).startswith("bang_ke_")}
        if phang:  # tệp đã chuẩn hóa (cột So_HD, Ngay_HD...): chỉ đọc sheet Bang_ke_, bỏ các sheet HĐĐT cùng tệp
            rows = phang.get("bang_ke_ban_ra" if ban_ra else "bang_ke_mua_vao")
            if rows:
                khop_sheet = True
                out += _bang_ke_chuan_hoa(p, rows, ky)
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
def ngay_so(v):
    """Nhận cả ngày gõ nhầm cuối tháng 30 ngày (như 31/09/2023 -> 30/09/2023) khi đọc sổ kế toán."""
    d = ngay(v)
    if d is not None:
        return d
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(20\d\d)", str(v or "").strip()[:10])
    if m:
        import calendar
        dd, mm, yy = int(m[1]), int(m[2]), int(m[3])
        if 1 <= mm <= 12 and calendar.monthrange(yy, mm)[1] < dd <= 31:
            return dt.date(yy, mm, calendar.monthrange(yy, mm)[1])
    return None


def _so_cai_nhieu_sheet(sheets):
    """Workbook gồm nhiều sheet sổ cái đặt tên theo số hiệu tài khoản ('111', '131', '154', '511', '632'...)."""
    tk_sheets = [(t.strip(), rs) for t, rs in sheets if re.fullmatch(r"[1-9]\d{2,3}", t.strip())]
    if len(tk_sheets) < 5:
        return None
    out = {}
    for tk, rows in tk_sheets:
        h = next((i for i, r in enumerate(rows[:15]) if any(chuan(c) == "diễn giải" for c in r)), None)
        if h is None or h + 1 >= len(rows):
            continue
        sub = rows[h + 1]
        c_no = next((i for i, c in enumerate(sub) if chuan(c) == "nợ"), None)
        c_co = next((i for i, c in enumerate(sub) if chuan(c) == "có"), None)
        c_ngay = next((i for i, c in enumerate(sub) if chuan(c) == "ngày"), None)
        if c_no is None or c_co is None:
            continue
        dk, ck, cs, ps_no, ps_co = (0.0, 0.0), None, None, 0.0, 0.0
        lay = lambda r, c: so_tien(r[c]) if c is not None and c < len(r) else 0.0
        for r in rows[h + 2:]:
            nhan = " ".join(chuan(x) for x in r[:6] if x not in (None, ""))
            if "số dư đầu" in nhan:
                dk = (lay(r, c_no), lay(r, c_co))
            elif "số phát sinh" in nhan or "cộng số phát sinh" in nhan or "cộng phát sinh" in nhan:
                if lay(r, c_no) or lay(r, c_co):
                    cs = (lay(r, c_no), lay(r, c_co))
            elif "số dư cuối" in nhan:
                ck = (lay(r, c_no), lay(r, c_co))
            elif c_ngay is not None and c_ngay < len(r) and ngay_so(r[c_ngay]):
                ps_no += lay(r, c_no)
                ps_co += lay(r, c_co)
        cs = cs or (ps_no, ps_co)
        if ck is None:
            net = (dk[0] - dk[1]) + cs[0] - cs[1]
            ck = (max(net, 0.0), max(-net, 0.0))
        out[tk] = dict(dk=dk, ck=ck, cs=cs)
    return out or None


def doc_so_cai(p):
    """{tài khoản: {dk, ck, cs}} với mỗi giá trị là (Nợ, Có)."""
    sheets = cac_sheet(p)
    nhieu = _so_cai_nhieu_sheet(sheets)
    if nhieu is not None:
        return nhieu
    rows = sheets[0][1]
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


def _so_chi_tiet_hai_cot(p, rows, tk):
    """Sổ có cột "Phát sinh Nợ", "Phát sinh Có", "Dư Nợ", "Dư Có". Bản in nhiều trang lặp tiêu đề và đổi vị trí cột giữa các trang.
    Kiểm: số dư đầu + phát sinh = số dư cuối; có dòng "Cộng" thì phát sinh phải khớp."""
    cot_ps, dk, no, co, cuoi, cong = None, (0.0, 0.0), 0.0, 0.0, None, None
    for r in rows:
        if cot(r, "Phát sinh Nợ") is not None:
            cot_ps = tuple(cot(r, x) for x in ("Phát sinh Nợ", "Phát sinh Có", "Dư Nợ", "Dư Có"))
            if None in cot_ps:
                raise ValueError(f"{p.name}: thiếu cột phát sinh hoặc số dư")
            continue
        if cot_ps is None:
            continue
        c_no, c_co, c_dn, c_dc = cot_ps
        lay = lambda c: so_tien(r[c]) if c < len(r) else 0.0
        nhan = next((chuan(x) for x in r[:8] if chuan(x).startswith(("số dư đầu", "số dư cuối", "cộng", "tổng cộng"))), "")
        if nhan.startswith("số dư đầu"):
            dk = (lay(c_dn), lay(c_dc))
        elif ngay(r[0]):
            no += lay(c_no)
            co += lay(c_co)
            cuoi = (lay(c_dn), lay(c_dc))
        elif nhan in ("cộng", "tổng cộng"):
            cong = (lay(c_no), lay(c_co))
    if cot_ps is None:
        raise ValueError(f"{p.name}: không thấy dòng tiêu đề cột")
    cuoi = cuoi or dk
    thieu = None
    if cong and any(cong) and (abs(cong[0] - no) > 5 or abs(cong[1] - co) > 5):
        # bản in mất dòng khi sang trang: chỉ nhận dòng "Cộng" khi nó khớp số dư đầu và cuối, và phải báo ra
        if abs((dk[0] - dk[1]) + cong[0] - cong[1] - (cuoi[0] - cuoi[1])) > 5:
            raise ValueError(f"{p.name}: cộng dòng khác dòng Cộng của sổ (Nợ {no - cong[0]:,.0f}, Có {co - cong[1]:,.0f})")
        thieu = (cong[0] - no, cong[1] - co)
        no, co = cong
    lech = (dk[0] - dk[1]) + no - co - (cuoi[0] - cuoi[1])
    if abs(lech) > 5:
        raise ValueError(f"{p.name}: số dư đầu + phát sinh khác số dư cuối {lech:,.0f}")
    return {tk: dict(dk=dk, ck=cuoi, cs=(no, co), thieu_dong=thieu)}


def _ma_hieu_tk(rows, tk):
    """True nếu tiêu đề có 'Mã hiệu : {tk}' hoặc 'Tài khoản {tk}'. TK con (6422 khi hỏi 642) vẫn nhận."""
    rx = re.compile(rf"(?:mã hiệu|tài khoản)\s*:?\s*{re.escape(tk)}\d*(?!\d)")
    return any(rx.search(chuan(x)) for r in rows[:15] for x in r)


def _so_chi_tiet_s03b(p, rows, tk):
    """Sổ chi tiết S03b-DNN: 'Mã hiệu : {tk}', tiêu đề hai tầng Nợ/Có, dòng Số dư đầu / Cộng phát sinh / Số dư cuối."""
    h = next((i for i, r in enumerate(rows[:20]) if cot(r, "Diễn giải") is not None), None)
    if h is None:
        raise ValueError(f"{p.name}: không thấy cột Diễn giải")
    phu = rows[h + 1] if h + 1 < len(rows) else []
    c_no = next((i for i, c in enumerate(phu) if chuan(c) == "nợ"), None)
    c_co = next((i for i, c in enumerate(phu) if chuan(c) == "có"), None)
    if c_no is None or c_co is None:
        c_no, c_co = cot(rows[h], "Nợ"), cot(rows[h], "Có")
    if c_no is None or c_co is None:
        raise ValueError(f"{p.name}: không thấy cột Nợ, Có")
    dk, no, co, cuoi, cong = (0.0, 0.0), 0.0, 0.0, None, None
    lay = lambda r, c: so_tien(r[c]) if c < len(r) else 0.0
    for r in rows[h + 1:]:
        nhan = next((chuan(x) for x in r[:8] if chuan(x).startswith(("số dư đầu", "số dư cuối", "cộng phát sinh", "cộng"))), "")
        if nhan.startswith("số dư đầu"):
            dk = (lay(r, c_no), lay(r, c_co))
        elif nhan.startswith(("cộng phát sinh", "cộng")):
            cong = (lay(r, c_no), lay(r, c_co))
        elif nhan.startswith("số dư cuối"):
            cuoi = (lay(r, c_no), lay(r, c_co))
        elif ngay(r[0] if r else None):
            no += lay(r, c_no)
            co += lay(r, c_co)
    thieu = None
    if cong and (abs(cong[0] - no) > 5 or abs(cong[1] - co) > 5):
        thieu = (cong[0] - no, cong[1] - co)
        no, co = cong
    if cuoi is None:
        net = (dk[0] - dk[1]) + no - co
        cuoi = (max(net, 0.0), max(-net, 0.0))
    lech = (dk[0] - dk[1]) + no - co - (cuoi[0] - cuoi[1])
    if abs(lech) > 5:
        raise ValueError(f"{p.name}: số dư đầu + phát sinh khác số dư cuối {lech:,.0f}")
    return {tk: dict(dk=dk, ck=cuoi, cs=(no, co), thieu_dong=thieu)}


def doc_so_chi_tiet(p, tk):
    """Sổ chi tiết một tài khoản (Số dư đầu, Cộng phát sinh, Số dư cuối; cột Phát sinh và Số dư tách Nợ, Có). Trả dạng như doc_so_cai."""
    sheets = cac_sheet(p)
    rows = next((rs for _, rs in sheets if _ma_hieu_tk(rs, tk)), sheets[0][1])
    if any(re.search(rf"tài khoản: ?{tk}(?!\d)", chuan(x)) for r in rows[:10] for x in r):
        return _so_chi_tiet_hai_cot(p, rows, tk)
    if any(re.search(rf"tài khoản {tk}(?!\d)", chuan(x)) for r in rows[:10] for x in r) and not any("mã hiệu" in chuan(x) for r in rows[:10] for x in r):
        pass  # bố cục sổ cái một tài khoản (tiêu đề "Tài khoản NNN")
    elif _ma_hieu_tk(rows, tk):
        return _so_chi_tiet_s03b(p, rows, tk)
    elif not any(re.search(rf"tài khoản {tk}(?!\d)", chuan(x)) for r in rows[:10] for x in r):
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


NXT_NHAN = (("tồn đầu kỳ", "đầu kỳ"), ("nhập trong kỳ",), ("xuất trong kỳ",), ("tồn cuối kỳ", "cuối kỳ"))


def _nxt_mot_sheet(rows):
    """{mã: [8 số]} của một sheet NXT có tiêu đề 'TỒN ĐẦU KỲ | NHẬP TRONG KỲ | XUẤT TRONG KỲ | TỒN CUỐI KỲ' (mỗi nhóm SL, TT); None nếu không phải."""
    h = next((i for i, r in enumerate(rows[:30]) if cot(r, "Mã hàng") is not None and cot(r, "Nhập trong kỳ") is not None), None)
    if h is None:
        return None
    H = rows[h]
    c_ma, dau = cot(H, "Mã hàng"), [cot(H, *n) for n in NXT_NHAN]
    if None in dau:
        return None
    ra = {}
    for r in rows[h + 2:]:
        ma = chu(r[c_ma]) if c_ma < len(r) else ""
        if not ma or chuan(ma).startswith(("tổng", "cộng")):
            continue
        so = [so_tien(r[s + k]) if s + k < len(r) and la_so(r[s + k]) else 0.0 for s in dau for k in (0, 1)]
        if any(so):
            ra[ma] = so
    return ra


NXT_THANG_THIEU = {}  # {tên tệp: [tháng không có sheet]} để báo cáo


def _thang_sheet(ten, rows, nam_tep):
    """(năm, tháng) của sheet NXT: tháng theo tên sheet ('01-24', '02', '03-23 dung'), năm theo hậu tố tên sheet,
    không có thì theo dòng 'THÁNG mm/yyyy', không có nữa thì theo năm trong tên tệp."""
    m = re.match(r"\s*(\d{1,2})(?:\s*[-_.]\s*(\d{2,4}))?", ten)
    if not m or not 1 <= int(m.group(1)) <= 12:
        return None
    if m.group(2):
        y = int(m.group(2))
        return (y + 2000 if y < 100 else y), int(m.group(1))
    tieu_de = next((re.search(r"tháng\s*\d{1,2}\s*/\s*(\d{4})", chuan(x)) for r in rows[:6] for x in r
                    if re.search(r"tháng\s*\d{1,2}\s*/\s*\d{4}", chuan(x))), None)
    return (int(tieu_de.group(1)) if tieu_de else nam_tep), int(m.group(1))


def _nxt_theo_thang(p, sheets):
    """Tệp NXT mỗi tháng một sheet: chỉ lấy sheet của năm ghi trong tên tệp, xếp theo tháng; đầu kỳ của tháng đầu,
    nhập xuất cộng các tháng, cuối kỳ của tháng cuối. Tháng không có sheet ghi vào NXT_THANG_THIEU."""
    nam = re.findall(r"(20\d{2})", p.stem)
    nam = int(nam[-1]) if nam else None
    theo = {}
    for ten, rows in sheets:
        t = _nxt_mot_sheet(rows)
        k = _thang_sheet(ten, rows, nam) if t is not None else None
        if k and (nam is None or k[0] == nam) and k not in theo:
            theo[k] = t
    if not theo:
        raise ValueError(f"{p.name}: không có sheet tháng nào của năm {nam}")
    thieu = [m for m in range(1, 13) if (nam, m) not in theo] if nam else []
    if thieu:
        NXT_THANG_THIEU[p.name] = thieu
    thang = [theo[k] for k in sorted(theo)]
    gom = {}
    for i, t in enumerate(thang):
        for ma, so in t.items():
            g = gom.setdefault(ma, [0.0] * 8)
            if i == 0:
                g[0:2] = so[0:2]
            g[2] += so[2]
            g[3] += so[3]
            g[4] += so[4]
            g[5] += so[5]
        for ma, g in gom.items():  # mặt hàng không còn trên sheet cuối thì cuối kỳ là 0
            g[6:8] = t.get(ma, [0.0] * 8)[6:8]
    items = [dict(ma=ma, so=so) for ma, so in gom.items() if any(so)]
    if not items:
        raise ValueError(f"{p.name}: không đọc được mặt hàng nào")
    return items, [sum(x["so"][i] for x in items) for i in range(8)]


def _nxt_ma_hieu(p, sheets):
    """Sheet tổng hợp SMART: 'Mã'/'hiệu', 'Tên VTHH', 'Tồn đầu kỳ' | 'Nhập trong kỳ' | 'Xuất trong kỳ' | 'Tồn cuối' (SL, GT)."""
    for _ten, rows in sheets:
        h = next((i for i, r in enumerate(rows[:20])
                  if any("tên vthh" in chuan(c) or chuan(c) in ("tên vt", "tên hàng") for c in r)
                  and any("tồn" in chuan(c) and "đầu" in chuan(c) for c in r)), None)
        if h is None:
            continue
        H = rows[h]
        c_ma = next((i for i, c in enumerate(H) if chuan(c) in ("mã", "mã hiệu", "mã hàng")), 0)
        dau = []
        for labs in (("tồn đầu kỳ", "tồn đầu"), ("nhập trong kỳ", "nhập"), ("xuất trong kỳ", "xuất"), ("tồn cuối kỳ", "tồn cuối")):
            j = next((i for i, c in enumerate(H) if any(chuan(c) == lab or chuan(c).startswith(lab) for lab in labs)), None)
            if j is None:
                dau = []
                break
            dau.append(j)
        if len(dau) != 4:
            continue
        items, tong = [], None
        for r in rows[h + 2:]:
            ma = chu(r[c_ma]) if c_ma < len(r) else ""
            if not ma:
                continue
            nums = [so_tien(r[s + k]) if s + k < len(r) else 0.0 for s in dau for k in (0, 1)]
            if chuan(ma).startswith(("tổng", "cộng")):
                tong = nums
            else:
                items.append(dict(ma=ma, so=nums))
        if items:
            return items, tong or [sum(x["so"][i] for x in items) for i in range(8)]
    return None


def _xnt_so_nhom(r, nhom):
    """8 số của một dòng: (SL, Trị giá VND) cho từng nhóm Tồn đầu, Nhập, Xuất, Tồn cuối. Trị giá VND là cột s+3."""
    out = []
    for s in nhom:
        out += [so_tien(r[s]) if s < len(r) else 0.0, so_tien(r[s + 3]) if s + 3 < len(r) else 0.0]
    return out


def _xnt_theo_lo(p, sheets):
    """Sổ XNT dạng 進耗存: mỗi dòng là một lô nhập (STT, Mã NL, ...), bốn nhóm Tồn đầu kỳ | Nhập | Xuất | Tồn cuối kỳ,
    mỗi nhóm có Số lượng, Đơn giá, Trị giá USD, Trị giá VND. Cộng các lô theo mã NL; dòng TỔNG là dòng tổng.
    Sheet thành phẩm (đuôi TP) bỏ qua. None nếu tệp không có dạng này."""
    for ten, rows in sheets:
        if chuan(ten).endswith("tp"):
            continue
        h = next((i for i, r in enumerate(rows[:12]) if cot(r, "Mã NL") is not None
                  and cot(r, "Tồn đầu kỳ") is not None and cot(r, "Nhập trong kỳ") is not None), None)
        if h is None:
            continue
        H = rows[h]
        c_ma = cot(H, "Mã NL")
        nhom = [cot(H, lab) for lab in ("Tồn đầu kỳ", "Nhập trong kỳ", "Xuất trong kỳ", "Tồn cuối kỳ")]
        sub = rows[h + 1] if h + 1 < len(rows) else []
        if None in nhom or any(s + 3 >= len(sub) or not chuan(sub[s + 3]).startswith("trị giá") for s in nhom):
            raise ValueError(f"{p.name}: nhóm tồn/nhập/xuất không đúng dạng SL, Đơn giá, Trị giá USD, Trị giá VND")
        ra, tong = {}, None
        for r in rows[h + 2:]:
            if not r:
                continue
            if any(chuan(x).startswith(("tổng", "cộng")) for x in r[:2]):
                tong = _xnt_so_nhom(r, nhom)
                continue
            if not la_so(r[0]):  # chỉ dòng có STT là một lô; dòng chữ ký, ghi chú bỏ qua
                continue
            ma = chu(r[c_ma]) if c_ma < len(r) else ""
            key = ma or (chu(r[c_ma + 1]) if c_ma + 1 < len(r) else "")
            if not key:
                continue
            acc = ra.setdefault(key, [0.0] * 8)
            for i, x in enumerate(_xnt_so_nhom(r, nhom)):
                acc[i] += x
        items = [dict(ma=k, so=v) for k, v in ra.items() if any(v)]
        if not items:
            raise ValueError(f"{p.name}: không đọc được lô hàng nào")
        return items, tong or [sum(x["so"][i] for x in items) for i in range(8)]
    return None


def doc_ton_kho(p):
    """Trả (mặt hàng, dòng tổng). Mỗi dòng 8 số: ĐK, Nhập, Xuất, CK, mỗi nhóm (lượng, tiền)."""
    sheets = cac_sheet(p)
    lo = _xnt_theo_lo(p, sheets)
    if lo is not None:
        return lo
    if _nxt_mot_sheet(sheets[0][1]) is not None:
        return _nxt_theo_thang(p, sheets)
    ma_hieu = _nxt_ma_hieu(p, sheets)
    if ma_hieu is not None:
        return ma_hieu
    rows = sheets[0][1]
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


def _cong_no_chi_tiet(p, rows, tk):
    """Sổ chi tiết công nợ nhiều đối tượng (khối "Tên khách hàng: ..." hoặc "Tên nhà cung cấp: ..."). Trả dạng bảng tổng hợp."""
    if not any(re.search(rf"tài khoản: ?{tk}(?!\d)", chuan(x)) for r in rows[:10] for x in r):
        raise ValueError(f"{p.name}: tiêu đề không phải tài khoản {tk}")
    h = next(i for i, r in enumerate(rows[:20]) if cot(r, "Diễn giải") is not None)
    H, sub = rows[h], rows[h + 1]
    c_nhom = [i for i, x in enumerate(sub) if chuan(x) in ("nợ", "có")]
    if len(c_nhom) != 4:
        raise ValueError(f"{p.name}: không thấy bốn cột Nợ, Có của phát sinh và số dư")
    c_no, c_co, c_dn, c_dc = c_nhom
    c_ngay = cot(H, "Ngày hạch toán")
    out, cur = [], None
    for r in rows[h + 2:]:
        dau = next((chu(x) for x in r[:3] if chuan(x).startswith(("tên khách hàng", "tên nhà cung cấp", "tên đối tượng"))), "")
        if dau and ":" in dau:
            cur = dict(ten=re.sub(r"\s*\(\s*\d+\s*\)\s*$", "", dau.split(":", 1)[1]).strip(), dk=0.0, no=0.0, co=0.0, ck=None)  # bỏ số đếm dòng
            out.append(cur)
            continue
        if any(chuan(x).startswith("số dòng") for x in r[:3]):
            break
        if cur is None:
            continue
        if any(chuan(x).startswith("số dư đầu") for x in r[:8]):
            cur["dk"] = so_tien(r[c_dn]) - so_tien(r[c_dc])
        elif ngay(r[c_ngay]):
            cur["no"] += so_tien(r[c_no])
            cur["co"] += so_tien(r[c_co])
            cur["ck"] = so_tien(r[c_dn]) - so_tien(r[c_dc])
    ra = []
    for v in out:
        if not (v["dk"] or v["no"] or v["co"]):
            continue
        ck = v["dk"] + v["no"] - v["co"]
        if v["ck"] is not None and abs(ck - v["ck"]) > 5:
            raise ValueError(f"{p.name}: đối tượng {v['ten'][:40]} số dư đầu + phát sinh khác số dư cuối")
        ra.append(dict(ma=v["ten"], ten=v["ten"], so=[max(v["dk"], 0), max(-v["dk"], 0), v["no"], v["co"], max(ck, 0), max(-ck, 0)]))
    if not ra:
        raise ValueError(f"{p.name}: không đọc được đối tượng nào")
    return ra, [sum(x["so"][i] for x in ra) for i in range(6)]


def doc_cong_no(p, tk):
    """Bảng tổng hợp công nợ: mỗi đối tượng 6 số (ĐK Nợ, ĐK Có, PS Nợ, PS Có, CK Nợ, CK Có)."""
    sheets = cac_sheet(p)
    uu = []
    for ten, rs in sheets:
        if chuan(ten) == "th":
            uu.append((ten, rs))
            continue
        if any("sổ tổng hợp công nợ" in chuan(x) for r in rs[:12] for x in r):
            uu.append((ten, rs))
    rows = [r for _, rs in (uu or sheets) for r in rs]
    if any(chuan(x).startswith("chi tiết công nợ") for r in rows[:8] for x in r):
        return _cong_no_chi_tiet(p, rows, tk)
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
    h = next((i for i, r in enumerate(rows[:20]) if cot(r, "Mã ĐT") is not None), None)
    if h is not None:  # "TỔNG HỢP NỢ PHẢI THU/TRẢ": STT | Mã ĐT | Tên đối tượng | Đầu kỳ | Phát sinh | Cuối kỳ, mỗi mục Nợ/Có
        if not any(re.match(rf"{tk}(?!\d)", chuan(x)) for r in rows[:h] for x in r):
            raise ValueError(f"{p.name}: tiêu đề không phải tài khoản {tk}")
        if any(chuan(x) == "usd" for r in rows[:h] for x in r):
            raise ValueError(f"{p.name}: bảng ngoại tệ USD, phải quy đổi trước khi cộng với VND")
        c_ma = cot(rows[h], "Mã ĐT")
        k = next((j for j in range(h, min(h + 3, len(rows))) if sum(chuan(x) in ("nợ", "có") for x in rows[j]) >= 6), None)
        if k is None:
            raise ValueError(f"{p.name}: không thấy hàng Nợ/Có của bảng công nợ")
        c_nhom = [i for i, x in enumerate(rows[k]) if chuan(x) in ("nợ", "có")][:6]
        out, tong = [], None
        for r in rows[k + 1:]:
            if not r:
                continue
            if any(chuan(x).startswith(("tổng cộng", "cộng")) for x in r[:3]):
                tong = [so_tien(r[j]) if j < len(r) else 0.0 for j in c_nhom]
                continue
            so = [so_tien(r[j]) if j < len(r) and la_so(r[j]) else 0.0 for j in c_nhom]
            ma = chu(r[c_ma]) if c_ma < len(r) else ""
            if ma and any(so):
                out.append(dict(ma=ma, ten=chu(r[c_ma + 1]) if c_ma + 1 < len(r) else ma, so=so))
        if not out:
            raise ValueError(f"{p.name}: không đọc được đối tượng nào")
        return out, tong or [sum(x["so"][i] for x in out) for i in range(6)]
    h = next((i for i, r in enumerate(rows[:20]) if r and chuan(r[0]).startswith(("mã khách hàng", "mã nhà cung cấp", "mã ncc", "mã kh"))
              and cot(r, "Dư đầu", "Đầu kỳ") is not None), None)
    if h is not None:  # "BẢNG TỔNG HỢP CÔNG NỢ": Mã | Tên | Dư đầu (Nợ, Có) | Phát sinh (Nợ, Có) | Dư cuối (Nợ, Có)
        if not any(re.search(rf"tài khoản\s*:?\s*\[?\s*{tk}", chuan(x)) for r in rows[:h] for x in r):
            raise ValueError(f"{p.name}: tiêu đề không phải tài khoản {tk}")
        H = rows[h]
        cot_so = [cot(H, *lab) + k for lab in (("Dư đầu", "Đầu kỳ"), ("Phát sinh",), ("Dư cuối", "Cuối kỳ")) for k in (0, 1)]
        for r in rows[h + 2:]:
            if r and any(chuan(x).startswith(("tổng cộng", "cộng")) for x in r[:2]):
                tong = [so_tien(r[j]) if j < len(r) else 0.0 for j in cot_so]
                continue
            so = [so_tien(r[j]) if j < len(r) and la_so(r[j]) else 0.0 for j in cot_so]
            if r and chu(r[0]) and any(so):
                out.append(dict(ma=chu(r[0]), ten=chu(r[1]), so=so))
        if not out:
            raise ValueError(f"{p.name}: không đọc được đối tượng nào")
        return out, tong or [sum(x["so"][i] for x in out) for i in range(6)]
    h = next((i for i, r in enumerate(rows[:20]) if r and chuan(r[0]) == "tt"
              and cot(r, "Tên đối tượng") is not None and cot(r, "Số dư đầu kỳ", "Dư đầu") is not None), None)
    if h is not None:  # "SỔ TỔNG HỢP CÔNG NỢ THEO ĐỐI TƯỢNG": TT | Mã | Tên | Đầu kỳ | Phát sinh | Cuối kỳ
        if not any(re.search(rf"tài khoản\s*:?\s*{tk}(?!\d)", chuan(x)) for r in rows[:h] for x in r):
            raise ValueError(f"{p.name}: tiêu đề không phải tài khoản {tk}")
        H = rows[h]
        cot_so = [cot(H, *lab) + k for lab in (("Số dư đầu kỳ", "Dư đầu"), ("Phát sinh",), ("Số dư cuối kỳ", "Dư cuối", "Cuối kỳ")) for k in (0, 1)]
        if None in cot_so:
            raise ValueError(f"{p.name}: thiếu cột số dư hoặc phát sinh")
        for r in rows[h + 2:]:
            if r and any(chuan(x).startswith(("tổng cộng", "cộng")) for x in r[:3]):
                tong = [so_tien(r[j]) if j < len(r) else 0.0 for j in cot_so]
                continue
            so = [so_tien(r[j]) if j < len(r) and la_so(r[j]) else 0.0 for j in cot_so]
            ma = chu(r[1]) if len(r) > 1 else ""
            if ma and any(so):
                out.append(dict(ma=ma, ten=chu(r[2]) if len(r) > 2 else ma, so=so))
        if not out:
            raise ValueError(f"{p.name}: không đọc được đối tượng nào")
        return out, tong or [sum(x["so"][i] for x in out) for i in range(6)]
    for r in rows:
        v = [x for x in r if x not in (None, "")]
        if len(v) == 9 and chu(v[2]).split(".")[0] == tk:
            out.append(dict(ma=chu(v[0]), ten=chu(v[1]), so=[so_tien(x) for x in v[3:]]))
        elif len(v) == 7 and chuan(v[0]).startswith(("tổng", "số dòng")):
            tong = [so_tien(x) for x in v[1:]]
    if not out:
        return _cong_no_theo_tieu_de(p, rows, tk) or (out, tong)
    return out, tong


def _cong_no_theo_tieu_de(p, rows, tk):
    """Bảng có dòng tiêu đề "Mã/Tên khách hàng, nhà cung cấp | ... | Số dư đầu kỳ | Phát sinh | Số dư cuối kỳ" (cột TK công nợ có thể trống)."""
    dau = ("mã khách", "mã nhà cung", "mã ncc", "mã kh", "tên khách", "tên nhà cung")
    h = next((i for i, r in enumerate(rows[:20]) if r and chuan(r[0]).startswith(dau) and any("đầu kỳ" in chuan(x) for x in r)), None)
    if h is None or not any(re.search(rf"tài khoản\s*:?\s*\[?\s*{tk}(?!\d)", chuan(x)) for r in rows[:h] for x in r):
        return None
    H = [chuan(x) for x in rows[h]]
    vi_tri = [next((j for j, x in enumerate(H) if lab in x), None) for lab in ("đầu kỳ", "phát sinh", "cuối kỳ")]
    if None in vi_tri:
        return None
    cot_so = [j + k for j in vi_tri for k in (0, 1)]
    co_ma = chuan(rows[h][0]).startswith("mã")
    out, tong = [], None
    for r in rows[h + 2:]:
        so = [so_tien(r[j]) if j < len(r) and la_so(r[j]) else 0.0 for j in cot_so]
        if r and any(chuan(x).startswith(("tổng", "cộng", "số dòng")) for x in r[:3]):
            if any(so):
                tong = so
            continue
        if r and chu(r[0]) and any(so):
            out.append(dict(ma=chu(r[0]), ten=chu(r[1]) if co_ma else chu(r[0]), so=so))
    if not out:
        return None
    return out, tong or [sum(x["so"][i] for x in out) for i in range(6)]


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


MA_GTGT = ("01", "842")


CT_DAU_KY = ("ct22",)  # số chuyển từ kỳ trước: lấy của tháng đầu quý
CT_CUOI_KY = ("ct43",)  # số chuyển kỳ sau: lấy của tháng cuối quý


def gop_thang_thanh_quy(thang):
    """{(năm, quý): lá XML gộp} từ {(năm, tháng): lá}. Chỉ tiêu phát sinh cộng ba tháng; ct22 lấy tháng đầu, ct43 tháng cuối.
    Quý thiếu tháng ghi `thang_thieu` để người đọc biết số chưa đủ quý."""
    nhom = {}
    for (y, m), leaf in thang.items():
        nhom.setdefault((y, (m - 1) // 3 + 1), {})[m] = leaf
    ra = {}
    for (y, q), ds in nhom.items():
        ms = sorted(ds)
        gop = dict(ds[ms[-1]])
        for k in {k for leaf in ds.values() for k in leaf if re.fullmatch(r"ct\d+[a-z]?", k)}:
            if k in CT_DAU_KY:
                gop[k] = ds[ms[0]].get(k, "")
            elif k in CT_CUOI_KY:
                gop[k] = ds[ms[-1]].get(k, "")
            else:
                gop[k] = str(sum(so_tien(leaf.get(k)) for leaf in ds.values()))
        gop["kyKKhai"] = f"{q}/{y}"
        gop["kieuKy"] = "Q"
        gop["loaiTKhai"] = "B" if any(leaf.get("loaiTKhai") == "B" for leaf in ds.values()) else "C"
        gop["thang_goc"] = ",".join(map(str, ms))
        thieu = [m for m in range(3 * q - 2, 3 * q + 1) if m not in ds]
        if thieu:
            gop["thang_thieu"] = ",".join(map(str, thieu))
        ra[(y, q)] = gop
    return ra


def doc_to_khai_gtgt(paths):
    """{(năm, quý): lá XML của bản có số lần bổ sung cao nhất}. Kê khai theo tháng: lấy bản cao nhất từng tháng rồi gộp quý."""
    best, best_m = {}, {}
    for p in paths:
        leaf = {}
        for e in ET.parse(p).getroot().iter():
            if len(e) == 0:
                leaf.setdefault(tag(e), (e.text or "").strip())
        m = re.fullmatch(r"(\d{1,2})/(\d{4})", leaf.get("kyKKhai", ""))
        # tờ khai TNCN quý cũng có kỳ "quý/năm" và ct23, ct34: chỉ nhận mã tờ khai GTGT khấu trừ
        if not m or "ct23" not in leaf or "ct34" not in leaf or leaf.get("maTKhai", "842") not in MA_GTGT:
            continue
        so_ky, lan = int(m.group(1)), int(leaf.get("soLan") or 0)
        theo_thang = leaf.get("kieuKy") == "M" or so_ky > 4
        dich = best_m if theo_thang else best
        key = (int(m.group(2)), so_ky)
        if key not in dich or lan > dich[key][0]:
            dich[key] = (lan, leaf)
    ra = {k: v[1] for k, v in best.items()}
    for k, v in gop_thang_thanh_quy({k: v[1] for k, v in best_m.items()}).items():
        ra.setdefault(k, v)  # quý đã khai theo quý thì giữ tờ khai quý
    return ra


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
