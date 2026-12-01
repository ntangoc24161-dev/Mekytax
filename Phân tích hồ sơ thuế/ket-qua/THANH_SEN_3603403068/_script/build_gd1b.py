"""Phần 2 GĐ1: bóc dữ liệu IN01-IN05, IN14, IN02; điền KQ1.1, KQ1.2, KQ1.3 v2 từ mẫu."""
import re, shutil, sys, datetime as dt
from pathlib import Path
from collections import defaultdict
import openpyxl
import build_gd1 as b
from ingest.xml_tkhai import parse_xml  # noqa: E402

RAW, MAU, OUT, XLS2 = b.RAW, b.MAU, b.OUT, b.XLS2
CQT_XML = RAW / "1. DU LIEU THO NGANH THUE" / "1.1. To khai XML"
PORTAL = RAW / "1. DU LIEU THO NGANH THUE" / "1.2. Hoa don dien tu"
BK25 = RAW / "2. HO SO NNT CUNG CAP" / "2.5. Bang ke mua vao ban ra"
TMS = RAW / "1. DU LIEU THO NGANH THUE" / "1.3. Nghia vu nop thue & Thong bao"


def rel(p: Path) -> str:
    return str(p.relative_to(RAW)).replace("\\", "/")


def mst_chuan(s):
    d = re.sub(r"\D", "", str(s or ""))
    if len(d) == 9:
        d = "0" + d  # BT6: 9 số thêm 0 đầu
    return d


# ---------- XML CQT ----------
def load_xml():
    gtgt, bctc, tndn, tncn = [], [], [], []
    for f in sorted(CQT_XML.glob("*")):
        if f.suffix.lower() != ".xml":
            continue
        t = parse_xml(f)
        if t is None:
            continue
        if t.loai == "gtgt":
            gtgt.append((t, f))
        elif t.loai == "bctc":
            bctc.append((t, f))
        elif t.loai == "tndn":
            tndn.append((t, f))
        elif t.loai == "tncn":
            tncn.append((t, f))
    return gtgt, bctc, tndn, tncn


def in03_rows(gtgt):
    latest = defaultdict(int)
    for t, _ in gtgt:
        latest[(t.nam, t.ky)] = max(latest[(t.nam, t.ky)], t.so_lan)
    rows = []
    for t, f in gtgt:
        r = {
            "Nam": t.nam, "Ky": t.ky,
            "Loai_TK": "C (chính thức)" if t.loai_tkhai == "C" else "B (bổ sung)",
            "Lan_BS": t.so_lan,
            "La_ban_hieu_luc": "Có" if t.so_lan == latest[(t.nam, t.ky)] else "Không",
            "Ngay_nop": "", "File_nguon": rel(f),
        }
        for k, v in t.chi_tieu.items():
            r["ct" + k] = v
        rows.append(r)
    rows.sort(key=lambda x: (x["Nam"], x["Ky"], x["Lan_BS"]))
    return rows


def in04_rows(bctc, tndn):
    rows = []
    for t, f in bctc:
        for ma, v in t.bctc_cdkt_cuoi.items():
            rows.append({"Nam": t.nam, "Bao_cao": "CDKT", "Ma_so": ma, "Chi_tieu": "",
                         "So_nam_nay": v, "So_nam_truoc": t.bctc_cdkt_dau.get(ma, ""),
                         "Che_do_KT": "", "File_nguon": rel(f)})
        for ma, v in t.bctc_kqkd.items():
            rows.append({"Nam": t.nam, "Bao_cao": "KQKD", "Ma_so": ma, "Chi_tieu": "",
                         "So_nam_nay": v, "So_nam_truoc": "", "Che_do_KT": "", "File_nguon": rel(f)})
    for t, f in tndn:
        for ma, v in t.chi_tieu.items():
            rows.append({"Nam": t.nam, "Bao_cao": "TNDN (QTT)", "Ma_so": ma, "Chi_tieu": "",
                         "So_nam_nay": v, "So_nam_truoc": "", "Che_do_KT": "", "File_nguon": rel(f)})
    return rows


def in05_rows(tncn):
    rows = []
    for t, f in tncn:
        rows.append({"Loai_dong": "QTT", "Nam": t.nam, "Ghi_chu":
                     "QTT đã nạp; 05-1/05-2 (NLD) CHƯA có - chưa bóc danh sách người lao động",
                     "File_nguon": rel(f)})
    return rows


def in01_rows():
    rows = []
    for f in sorted(PORTAL.glob("*.xlsx")):
        ws = openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0]
        chieu = None
        hdr = None
        for r in ws.iter_rows(values_only=True):
            cells = [str(x).strip() if x is not None else "" for x in r]
            joined = " ".join(c for c in cells if c)
            if "Số hóa đơn mua" in joined:
                chieu = "MUA"
                hdr = None
                continue
            if "Số hóa đơn bán" in joined:
                chieu = "BAN"
                hdr = None
                continue
            if cells and cells[0] == "STT" and "Số hóa đơn" in cells:
                hdr = {c: i for i, c in enumerate(cells) if c}
                continue
            if hdr and chieu and r and r[0] not in (None, "") and str(r[0]).strip().isdigit():
                g = lambda name: r[hdr[name]] if name in hdr and hdr[name] < len(r) else None
                ngay = g("Ngày lập")
                if isinstance(ngay, str) and len(ngay) >= 10:
                    try:
                        ngay = dt.datetime.strptime(ngay[:10], "%Y-%m-%d")
                    except ValueError:
                        pass
                nam = ngay.year if isinstance(ngay, dt.datetime) else None
                quy = ((ngay.month - 1) // 3 + 1) if isinstance(ngay, dt.datetime) else None
                thang = ngay.month if isinstance(ngay, dt.datetime) else None
                mst_nb = str(g("MST người bán") or "")
                mst_nm = str(g("MST người mua") or "")
                dt_chuan = mst_chuan(mst_nb if chieu == "MUA" else mst_nm)
                trang = str(g("Tình trạng HĐ") or "")
                rows.append({
                    "Chieu": chieu, "Nam": nam, "Quy": quy, "Thang": thang,
                    "Ky_hieu_HD": g("Ký hiệu HĐ") or "", "So_HD": str(g("Số hóa đơn") or ""),
                    "Ngay_HD": ngay, "MST_NB": mst_nb, "Ten_NB": g("Tên người bán") or "",
                    "MST_NM": mst_nm, "Ten_NM": g("Tên người mua") or "",
                    "MST_DoiTac_chuan": dt_chuan, "Mat_hang": g("Mặt hàng") or "",
                    "DVT": g("Đơn vị tính") or "", "So_luong": g("Số lượng"),
                    "Don_gia": g("Đơn giá"), "GT_chua_thue": g("Tiền chưa thuế"),
                    "Thue_suat": g("Thuế suất"), "Thue_GTGT": g("Tiền thuế GTGT"),
                    "Tong_TT": g("Tổng thanh toán") or g("Tổng thanh toá"),
                    "Trang_thai_HD": trang,
                    "HD_lien_quan": "",
                    "Tinh_vao_tong": "Có" if trang in ("Hóa đơn mới", "1") else "Không (cần rà: trạng thái khác mới)",
                    "Hinh_thuc_TT": "",
                    "Khoa_DC": f"{g('Ký hiệu HĐ') or ''}|{g('Số hóa đơn') or ''}|{dt_chuan}",
                    "File_nguon": rel(f),
                })
    return rows


def in02_rows():
    rows = []
    for f in sorted(BK25.glob("*.xls*")):
        src = XLS2 / (rel(f).replace("/", "_").replace("\\", "_") + "x") if f.suffix.lower() == ".xls" else f
        if not src.exists():
            continue
        if "bảng kê" not in f.name.lower() and "bang ke" not in f.name.lower() and "bang_ke" not in f.name.lower():
            continue
        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        for ws in wb.worksheets:
            chieu = "MUA" if "MUA" in ws.title.upper() else ("BAN" if "BÁN" in ws.title.upper() or "BAN" in ws.title.upper() else None)
            if chieu is None:
                continue
            hdr = None
            for r in ws.iter_rows(values_only=True):
                cells = [str(x).strip() if x is not None else "" for x in r]
                if hdr is None and any("Số hóa đơn" in c for c in cells):
                    hdr = {}
                    for i, c in enumerate(cells):
                        if c:
                            hdr.setdefault(c, i)
                    continue
                if hdr is None:
                    continue
                so = r[hdr_idx(hdr, "Số hóa đơn")] if hdr_idx(hdr, "Số hóa đơn") is not None else None
                if so in (None, "") or any("Tổng" in c for c in cells):
                    continue
                ngay = r[hdr_idx(hdr, "Ngày hóa đơn")] if hdr_idx(hdr, "Ngày hóa đơn") is not None else None
                if isinstance(ngay, str):
                    try:
                        ngay = dt.datetime.strptime(ngay[:10], "%d/%m/%Y")
                    except ValueError:
                        pass
                mst_col = hdr_idx(hdr, "Mã số thuế người")
                mst_goc = str(r[mst_col]) if mst_col is not None and r[mst_col] is not None else ""
                ten_col = hdr_idx(hdr, "Tên người mua") or hdr_idx(hdr, "Tên người bán")
                gt_col = hdr_idx(hdr, "Doanh số bán chưa thuế") or hdr_idx(hdr, "Giá trị HHDV mua")
                thue_col = hdr_idx(hdr, "Thuế GTGT")
                gt = r[gt_col] if gt_col is not None else None
                thue = r[thue_col] if thue_col is not None else None
                nam = ngay.year if isinstance(ngay, dt.datetime) else None
                rows.append({
                    "Chieu": chieu, "Nam": nam,
                    "Quy": ((ngay.month - 1) // 3 + 1) if isinstance(ngay, dt.datetime) else None,
                    "Thang": ngay.month if isinstance(ngay, dt.datetime) else None,
                    "Ky_hieu_HD": "", "So_HD": str(so), "Ngay_HD": ngay,
                    "MST_goc": mst_goc, "MST_chuan": mst_chuan(mst_goc),
                    "Ten_DoiTac": r[ten_col] if ten_col is not None else "",
                    "Mat_hang": r[hdr_idx(hdr, "Mặt hàng")] if hdr_idx(hdr, "Mặt hàng") is not None else "",
                    "DVT": "", "So_luong": None,
                    "GT_chua_thue": gt, "Thue_suat": r[hdr_idx(hdr, "Thuế suất")] if hdr_idx(hdr, "Thuế suất") is not None else "",
                    "Thue_GTGT": thue,
                    "Tong_tien": (gt or 0) + (thue or 0) if isinstance(gt, (int, float)) else None,
                    "Nhom_HHDV": "", "Da_loc_tong_cong": "Có", "Tinh_vao_tong": "Có",
                    "Trang_thai_DC": "CHI_CO_BK",
                    "BT6_ghi_chu": "MST chuẩn hóa (9 số thêm 0)" if len(re.sub(r"\D", "", mst_goc)) == 9 else "",
                    "Khoa_DC": f"|{so}|{mst_chuan(mst_goc)}",
                    "File_nguon": rel(f) + f" [{ws.title}]",
                })
    return rows


def hdr_idx(hdr, name):
    for k, i in hdr.items():
        if k.startswith(name):
            return i
    return None


def in14_rows():
    rows = []
    for f in sorted(TMS.glob("*")):
        if f.suffix.lower() not in (".xlsx", ".xls", ".xlsm"):
            continue
        src = XLS2 / (rel(f).replace("/", "_").replace("\\", "_") + "x") if f.suffix.lower() == ".xls" else f
        if not src.exists():
            continue
        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        for ws in wb.worksheets:
            for r in ws.iter_rows(values_only=True):
                txt = " | ".join(str(x) for x in r if x not in (None, ""))
                if not txt:
                    continue
                rows.append({"MST": b.MST, "Loai_ban_ghi": f.stem[:60], "Noi_dung": txt[:300],
                             "Nguon_TMS": "Thư mục 1.3 (chưa ánh xạ cột)", "File_nguon": rel(f) + f" [{ws.title}]"})
    return rows


# ---------- ghi file ----------
def copy_template(mau_name: str, out_name: str) -> Path:
    dst = OUT / out_name
    shutil.copy(MAU / mau_name, dst)
    return dst


def fill_label_values(ws, pairs):
    """Tìm ô nhãn, ghi giá trị vào ô kế bên nếu đang trống."""
    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue
            for label, val in pairs.items():
                if cell.value.strip().startswith(label):
                    col = cell.column + 1
                    while col <= ws.max_column:
                        nxt = ws.cell(cell.row, col)
                        if type(nxt).__name__ == "MergedCell":
                            col += 1
                            continue
                        if nxt.value in (None, ""):
                            nxt.value = val
                            nxt.font = b.FONT
                        break
