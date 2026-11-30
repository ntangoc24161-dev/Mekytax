# -*- coding: utf-8 -*-
"""Dung GD1 cho Thanh Sen (MST 3603403068, ky 2024-2025) tu MAU_FILE_TONG_HOP.
Chay: python build_gd1.py A   (KQ1.1 + KQ1.2 tru IN02, in header bang ke)
      python build_gd1.py B   (them IN02 + KQ1.3)
"""
import sys, os, re, csv, json, datetime, xlrd, openpyxl
from collections import defaultdict
from copy import copy
from openpyxl.formula.translate import Translator
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

CASE = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068"
OUT = os.path.join(CASE, "4. KET QUA PHAN TICH")
TPL = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP"
SCR = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\scratch\tt1"
MST = "3603403068"
TODAY = datetime.date(2026, 11, 27)
VER = "v1"
KYTXT = "2024-2025"
NAMS = (2024, 2025)
STAGE = sys.argv[1] if len(sys.argv) > 1 else "A"


# ---------- helpers ----------
def pdate(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = str(v).strip()[:10]
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return None


def grid(path):
    if path.lower().endswith(".xls"):
        sh = xlrd.open_workbook(path).sheets()[0]
        return [sh.row_values(i) for i in range(sh.nrows)]
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def find_col(hdr, *keys, exact=False):
    for i, h in enumerate(hdr):
        hs = str(h or "").strip().lower()
        if exact and hs == keys[0].lower():
            return i
        if not exact and all(k.lower() in hs for k in keys):
            return i
    return None


def set_fmt(c, val, h):
    c.font = Font(name="Times New Roman", size=c.font.sz or 10,
                  bold=c.font.b, italic=c.font.i, color=c.font.color)
    if isinstance(val, datetime.date) or (h and re.search(r"Ngay|Han_", h)):
        c.number_format = "dd/mm/yyyy"
    elif isinstance(val, (int, float)) and not isinstance(val, bool):
        c.number_format = "#,##0" if float(val).is_integer() else "#,##0.00"


def write_sheet(ws, rows, hdr_row=2):
    """Ghi rows (list dict theo ten cot) vao sheet mau; xoa dong vi du; giu cong thuc mau."""
    hdr = [c.value for c in ws[hdr_row]]
    ex = {}
    for ci in range(1, ws.max_column + 1):
        c = ws.cell(hdr_row + 1, ci)
        f = c.value if isinstance(c.value, str) and c.value.startswith("=") else None
        ex[ci] = (copy(c._style), f)
    tmpl_last = ws.max_row
    if ws.max_row > hdr_row:
        ws.delete_rows(hdr_row + 1, ws.max_row - hdr_row)
    r = hdr_row + 1
    last_new = hdr_row + len(rows)
    for row in rows:
        for ci, h in enumerate(hdr, start=1):
            if h is None:
                continue
            style, ftmpl = ex.get(ci, (None, None))
            if ftmpl:
                f = Translator(ftmpl, origin=f"{get_column_letter(ci)}{hdr_row+1}").translate_formula(
                    f"{get_column_letter(ci)}{r}")
                # cong thuc tham chieu tuyet doi toi dong cuoi mau -> dong cuoi moi
                f = re.sub(r"\$(\d+)", lambda m: f"${last_new}" if int(m.group(1)) == tmpl_last else m.group(0), f)
                val = f
            else:
                val = row.get(h)
            c = ws.cell(r, ci)
            if style is not None:
                c._style = copy(style)
            c.value = val
            set_fmt(c, val, h)
        r += 1
    # do rong cot theo noi dung (tran 60)
    for ci, h in enumerate(hdr, start=1):
        if h is None:
            continue
        mx = len(str(h))
        for rr in range(hdr_row + 1, min(r, hdr_row + 300)):
            v = ws.cell(rr, ci).value
            if v is not None and not (isinstance(v, str) and v.startswith("=")):
                mx = max(mx, len(str(v)) if not isinstance(v, datetime.date) else 10)
        ws.column_dimensions[get_column_letter(ci)].width = min(60, max(10, mx + 2))
    return len(rows)


def header_names(ws, hdr_row=2):
    return [c.value for c in ws[hdr_row]]


# ---------- nguon ----------
INV = list(csv.DictReader(open(os.path.join(SCR, "inv.csv"), encoding="utf-8")))
XML = json.load(open(os.path.join(SCR, "xml_all.json"), encoding="utf-8"))
SHA2REL = defaultdict(list)
for r in INV:
    SHA2REL[r["sha256"]].append(r["rel"])


def norm(rel):
    return rel.replace("/", "\\")


def cqt_rel(rel):
    return norm(rel).startswith("1. DU LIEU THO NGANH THUE")


def xml_by_sha(sha):
    for x in XML:
        if x.get("sha") == sha:
            return x
    return None


def ky_of(x):
    k = str(x.get("kyKKhai") or "")
    m = re.match(r"^(\d)/(\d{4})$", k)
    if m:
        return ("Q", int(m.group(2)), int(m.group(1)))
    m = re.match(r"^(\d{4})$", k)
    if m:
        return ("Y", int(m.group(1)), 0)
    return (None, None, None)


def sel_key(x):
    return (pdate(x.get("ngayLap")) or datetime.date(1900, 1, 1), int(float(x.get("soLan") or 0)))


# chon ban hieu luc: ban moi nhat theo ngay lap (dung cho moi ky)
def pick(maTK, kind):
    groups = defaultdict(list)
    for x in XML:
        if str(x.get("maTKhai")) != maTK or x.get("dup_of_earlier"):
            continue
        if not any(cqt_rel(r) for r in SHA2REL.get(x.get("sha"), [])):
            continue
        k, nam, q = ky_of(x)
        if k != kind or nam not in NAMS:
            continue
        groups[(nam, q)].append(x)
    chosen, superseded = {}, []
    for key, lst in groups.items():
        lst.sort(key=sel_key)
        chosen[key] = lst[-1]
        superseded += lst[:-1]
    return chosen, superseded


GTGT, GTGT_OLD = pick("842", "Q")
TNDN, TNDN_OLD = pick("892", "Y")
BCTC, BCTC_OLD = pick("402", "Y")
TNCN, TNCN_OLD = pick("953", "Y")


def xml_file_rel(x):
    rels = [r for r in SHA2REL.get(x.get("sha"), []) if cqt_rel(r)]
    return rels[0] if rels else None


def base(rel):
    return os.path.basename(rel) if rel else ""


# ---------- IN00 manifest ----------
def in_code_for_rel(rel):
    rel = norm(rel)
    n = rel.lower()
    if rel.startswith("1. DU LIEU THO NGANH THUE\\1.2"):
        return "IN01"
    if rel.startswith("1. DU LIEU THO NGANH THUE\\1.3"):
        return "IN14"
    if "gtgt" in n:
        return "IN03"
    if "tndn" in n or "bctc" in n or "thuyet_minh" in n or "thuyet minh" in n:
        return "IN04"
    if "tncn" in n:
        return "IN05"
    if "to_khai" in n:
        return "IN03/IN04/IN05 (tờ khai gốc)"
    if rel.startswith("1. DU LIEU THO NGANH THUE\\1.1"):
        return "IN00 (danh sách)"
    if rel.startswith("3."):
        return "IN07"
    return "Khác"


def xu_ly_cqt(rel, x):
    rel = norm(rel)
    n = rel.lower()
    if x is not None and x.get("dup_of_earlier"):
        return "Trùng hash (bỏ)"
    if x is not None:
        key = ky_of(x)
        if key[0] in ("Q", "Y") and key[1] in NAMS:
            if x.get("sha") in [v.get("sha") for v in list(GTGT.values()) + list(TNDN.values()) + list(BCTC.values()) + list(TNCN.values())]:
                return "Đã nạp (bản mới nhất của kỳ)"
            return "Giữ làm lịch sử (bản cũ của kỳ)"
        return "Ngoài kỳ 2024-2025 (không nạp)"
    if rel.startswith("1. DU LIEU THO NGANH THUE\\1.2"):
        return "Đã nạp IN01 (lọc 2024-2025)"
    if rel.startswith("1. DU LIEU THO NGANH THUE\\1.3"):
        if "lich su" in n:
            return "Không nạp: nghi dữ liệu đơn vị khác (có tên TT Biên Hòa), cần cán bộ xác minh"
        if "nghia_vu_ke_khai" in n:
            return "Đã nạp IN14 (sheet Chi_tiet)"
        return "Chưa trích (ngoài phạm vi IN14 đã nạp)"
    if rel.startswith("3."):
        return "Chưa nạp GĐ1 (dùng ở GĐ2 IN07)"
    return "Chưa trích"


def manifest_rows(prefix_filter):
    rows = []
    n = 0
    for r in INV:
        rel = r["rel"]
        if not prefix_filter(rel):
            continue
        n += 1
        ext = os.path.splitext(rel)[1].lower().lstrip(".")
        x = xml_by_sha(r["sha256"]) if ext == "xml" else None
        ban_bs = "Có" if re.search(r"bo sung|bổ sung|\bBS\b|L01", rel, re.I) else "Không"
        if x is not None and str(x.get("loaiTKhai")) == "B":
            ban_bs = "Có"
        moi = ""
        if x is not None:
            cur = [GTGT, TNDN, BCTC, TNCN]
            is_cur = any(v is x for d in cur for v in d.values())
            if is_cur:
                moi = "Có"
            elif ky_of(x)[1] in NAMS:
                moi = "Không"
        rows.append({
            "Ma_nguon": f"N{n:03d}", "Ma_IN": in_code_for_rel(rel),
            "Loai_nguon": "CQT" if cqt_rel(rel) else "DN",
            "Dinh_dang": ext.upper(), "Ngay_nhan": None, "Ky_tu": None, "Ky_den": None,
            "Ma_bam": r["sha256"], "Ban_bo_sung": ban_bs, "La_ban_moi_nhat": moi,
            "So_dong_doc": None, "So_dong_loi": None,
            "Xu_ly_nguon": xu_ly_cqt(rel, x), "Ghi_chu": None,
            "File_nguon": rel,
        })
    return rows


# ---------- builders: KQ1.1 ----------
def nld_rows():
    """Dong NLD tu phu luc 05-1 va 05-2 trong XML quyet toan TNCN (953), moi nam chon 1 ban."""
    import xml.etree.ElementTree as ET
    def tg(t):
        return t.split("}")[-1]
    rows = []
    for k, x in sorted(TNCN.items()):
        rel = xml_file_rel(x)
        if not rel:
            continue
        root = ET.parse(os.path.join(CASE, rel)).getroot()
        for el in root.iter():
            name = tg(el.tag)
            if name not in ("PLuc_05_1_BK_QTT", "PLuc_05_2_BK_QTT"):
                continue
            for c in el:
                if tg(c.tag) != "BKeCTietCNhan":
                    continue
                d = {tg(g.tag): (g.text or "").strip() for g in c}
                if name == "PLuc_05_1_BK_QTT":
                    rows.append({"Loai_dong": "NLD", "Nam": k[0], "Ho_ten": d.get("ct07"),
                                 "CCCD": d.get("ct09"), "MST_CN": d.get("ct08"),
                                 "Nguon_BK": "05-1",
                                 "Tong_TNCT": num(d.get("ct12")), "Thue_da_KT": num(d.get("ct19")),
                                 "Ghi_chu": f"Giấy tờ: {d.get('ct09a_ten', '')}. Ánh xạ ct12/ct19 theo tag XML, chưa đối chiếu mẫu 05-1",
                                 "File_nguon": base(rel)})
                else:
                    rows.append({"Loai_dong": "NLD", "Nam": k[0], "Ho_ten": d.get("ct07"),
                                 "CCCD": d.get("ct09"), "MST_CN": d.get("ct08"),
                                 "Nguon_BK": "05-2",
                                 "Ghi_chu": "Phụ lục 05-2: chưa ánh xạ số liệu",
                                 "File_nguon": base(rel)})
    return rows


def build_kq11():
    wb = openpyxl.load_workbook(os.path.join(TPL, "KQ1.1_Kiem_ke_CQT.xlsx"))
    out = {}

    # IN00
    ws = wb["IN00_Manifest"]
    out["IN00_Manifest"] = write_sheet(ws, manifest_rows(cqt_rel))

    # IN01 HDDT portal
    ws = wb["IN01_HDDT"]
    hdr = header_names(ws)
    rows = []
    for rel in ["1. DU LIEU THO NGANH THUE\\1.2. Hoa don dien tu\\HDDT_MUAVAO_CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN.xlsx",
                "1. DU LIEU THO NGANH THUE\\1.2. Hoa don dien tu\\HDDT_BAN RA_CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN.xlsx"]:
        path = os.path.join(CASE, rel)
        g = grid(path)
        hi = next(i for i, rr in enumerate(g) if str(rr[0]).strip() == "STT")
        h = [str(x or "").strip() for x in g[hi]]
        ix = {
            "ky_hieu": find_col(h, "Ký hiệu HĐ", exact=True),
            "so": find_col(h, "Số hóa đơn", exact=True),
            "ngay": find_col(h, "Ngày lập", exact=True),
            "mst_nb": find_col(h, "MST người bán", exact=True),
            "ten_nb": find_col(h, "Tên người bán", exact=True),
            "mst_nm": find_col(h, "MST người mua", exact=True),
            "ten_nm": find_col(h, "Tên người mua", exact=True),
            "mat_hang": find_col(h, "Mặt hàng", exact=True),
            "dvt": find_col(h, "Đơn vị tính", exact=True),
            "sl": find_col(h, "Số lượng", exact=True),
            "dg": find_col(h, "Đơn giá", exact=True),
            "chua_thue": find_col(h, "Tiền chưa thuế", exact=True),
            "thue_suat": find_col(h, "thuế suất"),
            "thue": find_col(h, "Tiền thuế GTGT", exact=True),
            "tong": find_col(h, "Tổng thanh toán", exact=True),
            "tt": find_col(h, "Tình trạng HĐ", exact=True),
        }
        print("IN01 map", os.path.basename(path)[:30], {k: (v, h[v] if v is not None else None) for k, v in ix.items()})
        chieu = "MUA" if "MUA" in rel else "BAN"
        for rr in g[hi + 1:]:
            if not str(rr[0]).strip().isdigit():
                continue
            d = pdate(rr[ix["ngay"]])
            if d is None or d.year not in NAMS:
                continue
            mst_nb = str(rr[ix["mst_nb"]] or "").strip()
            mst_nm = str(rr[ix["mst_nm"]] or "").strip()
            rows.append({
                "Chieu": chieu, "Nam": d.year, "Quy": (d.month - 1) // 3 + 1, "Thang": d.month,
                "Ky_hieu_HD": str(rr[ix["ky_hieu"]] or "").strip(),
                "So_HD": str(rr[ix["so"]] or "").strip(),
                "Ngay_HD": d, "MST_NB": mst_nb, "Ten_NB": str(rr[ix["ten_nb"]] or "").strip(),
                "MST_NM": mst_nm, "Ten_NM": str(rr[ix["ten_nm"]] or "").strip(),
                "MST_DoiTac_chuan": mst_nm if chieu == "BAN" else mst_nb,
                "Mat_hang": str(rr[ix["mat_hang"]] or "").strip() or None,
                "DVT": str(rr[ix["dvt"]] or "").strip() or None,
                "So_luong": num(rr[ix["sl"]]), "Don_gia": num(rr[ix["dg"]]),
                "GT_chua_thue": num(rr[ix["chua_thue"]]),
                "Thue_suat": str(rr[ix["thue_suat"]] or "").strip() or None,
                "Thue_GTGT": num(rr[ix["thue"]]), "Tong_TT": num(rr[ix["tong"]]),
                "Trang_thai_HD": str(rr[ix["tt"]] or "").strip() or None,
                "HD_lien_quan": None,
            })
    rows.sort(key=lambda r: (r["Chieu"], r["Ngay_HD"], r["So_HD"]))
    out["IN01_HDDT"] = write_sheet(ws, rows)
    out["_in01_rows"] = rows

    # IN03 GTGT
    ws = wb["IN03_ToKhai_GTGT"]
    hdr = header_names(ws)
    rows = []
    for (nam, q), x in sorted(GTGT.items()):
        r = {"Nam": nam, "Ky": f"Q{q}", "Loai_TK": "Bổ sung" if str(x.get("loaiTKhai")) == "B" else "Chính thức",
             "Lan_BS": int(float(x.get("soLan") or 0)), "La_ban_hieu_luc": "Có",
             "Ngay_nop": pdate(x.get("ngayLap"))}
        for h_ in hdr:
            if h_ and re.match(r"^ct\d", str(h_)) and h_ in x["vals"]:
                r[h_] = num(x["vals"][h_])
        rows.append(r)
    out["IN03_ToKhai_GTGT"] = write_sheet(ws, rows)

    # IN04 BCTC + TNDN
    ws = wb["IN04_BCTC_TNDN"]
    rows = []
    for nam, x in sorted(BCTC.items()):
        for k, v in x["vals"].items():
            if re.match(r"^ct\d+$", k) and num(v) is not None:
                rows.append({"Nam": nam[0], "Bao_cao": "BCTC", "Ma_so": k[2:], "Chi_tieu": None,
                             "So_nam_nay": num(v), "So_nam_truoc": None,
                             "Che_do_KT": "Chưa xác định (K7)", "File_nguon": base(xml_file_rel(x))})
    for nam, x in sorted(TNDN.items()):
        for k, v in x["vals"].items():
            if re.match(r"^ct\d+$", k) and num(v) is not None:
                rows.append({"Nam": nam[0], "Bao_cao": "TNDN (QTT 03)", "Ma_so": k[2:], "Chi_tieu": None,
                             "So_nam_nay": num(v), "So_nam_truoc": None, "Che_do_KT": None,
                             "File_nguon": base(xml_file_rel(x))})
    out["IN04_BCTC_TNDN"] = write_sheet(ws, rows)

    # IN05: chi ghi QTT TNCN (aggregate) khi ro cot; hien chua nap dong NLD
    ws = wb["IN05_NLD_TNCN"]
    qtt_rows = nld_rows() + [{"Loai_dong": "QTT", "Nam": k[0],
                 "Ghi_chu": "Quyết toán 953; chi tiết người lao động ở các dòng NLD cùng năm",
                 "File_nguon": base(xml_file_rel(x))} for k, x in sorted(TNCN.items())]
    out["IN05_NLD_TNCN"] = write_sheet(ws, qtt_rows)

    # IN14 TMS
    ws = wb["IN14_TMS_Nghia_vu"]
    rows = []
    g = openpyxl.load_workbook(os.path.join(CASE, "1. DU LIEU THO NGANH THUE", "1.3. Nghia vu nop thue & Thong bao",
                                            "Nghia_vu_ke_khai_THANH_SEN_3603403068.xlsx"), read_only=True, data_only=True)["Chi_tiet"]
    gg = [list(r) for r in g.iter_rows(values_only=True)]
    h = [str(x or "").strip() for x in gg[0]]
    iq = {k: find_col(h, k, exact=True) for k in ["Mã số thuế", "Tên nghĩa vụ kê khai", "Kỳ tính thuế", "Tên kỳ tính thuế",
                                                   "Hạn nộp", "Ngày nộp tờ khai", "Số ngày nộp quá hạn", "Trạng thái nộp TK",
                                                   "Tên trạng thái NVK", "Số quyết định phạt"]}
    for rr in gg[1:]:
        if rr[iq["Mã số thuế"]] is None:
            continue
        m = re.search(r"(\d{4})", str(rr[iq["Tên kỳ tính thuế"]] or ""))
        nam = int(m.group(1)) if m else None
        if nam not in NAMS:
            continue
        rows.append({
            "MST": str(rr[iq["Mã số thuế"]]).strip(), "Loai_ban_ghi": "KE_KHAI",
            "Sac_thue": str(rr[iq["Tên nghĩa vụ kê khai"]] or "").strip(),
            "Ky_thue": str(rr[iq["Kỳ tính thuế"]] or "").strip(), "Nam": nam,
            "Han_nop": pdate(rr[iq["Hạn nộp"]]), "Ngay_nop": pdate(rr[iq["Ngày nộp tờ khai"]]),
            "Lan_nop": None, "So_phai_nop": None, "So_da_nop": None, "So_no": None,
            "So_thong_bao": None, "Ngay_thong_bao": None,
            "Noi_dung": f"Trạng thái: {rr[iq['Trạng thái nộp TK']] or ''}; số ngày quá hạn: {rr[iq['Số ngày nộp quá hạn']] or 0}",
            "Nguon_TMS": "Chi_tiet", "File_nguon": "Nghia_vu_ke_khai_THANH_SEN_3603403068.xlsx",
        })
    out["IN14_TMS_Nghia_vu"] = write_sheet(ws, rows)
    out["_in14_rows"] = rows

    path = os.path.join(OUT, f"KQ1.1_Kiem_ke_CQT_{MST}_{KYTXT}_{VER}.xlsx")
    wb.save(path)
    return path, out


if __name__ == "__main__":
    if STAGE == "A":
        p, info = build_kq11()
        print("SAVED", p)
        print({k: v for k, v in info.items() if not k.startswith("_")})
