"""GĐ1 (Lệnh 1) v1.4 cho THANH_SEN 3603403068.
Đọc nguồn gốc (chỉ đọc), sao mẫu MAU_FILE_TONG_HOP, điền IN00-IN14 và KQ1.3.
Không sửa file nguồn. Ghi vào brain ket-qua\\THANH_SEN_3603403068\\ (v2).
"""
import sys, hashlib, shutil, re, datetime as dt
from pathlib import Path
from collections import Counter, defaultdict
import openpyxl
from openpyxl.styles import Font

ENGINE = Path(r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\skills\phan-tich-ho-so-thue\engine")
sys.path.insert(0, str(ENGINE))
from ingest.xml_tkhai import parse_xml, sniff_xml  # noqa: E402

RAW = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068")
SCR = Path(__file__).resolve().parent
XLS2 = SCR / "xls2xlsx"
MAU = Path(r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep\MAU_FILE_TONG_HOP")
OUT = Path(r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\ket-qua\THANH_SEN_3603403068")
MST = "3603403068"
TEN = "CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN"
KY = "2024-2025"
VER = "v2"
TODAY = dt.date.today().isoformat()
FONT = Font(name="Times New Roman", size=11)
SKIP_TOP = {"0. BIEN BAN"}
OLD_TOP = {"4. KET QUA PHAN TICH"}


def sha(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def map_in(rel: str) -> str:
    r = rel.replace("\\", "/")
    low = r.lower()
    if "1.1. to khai xml" in low:
        if "gtgt" in low or "_01_gtgt" in low:
            return "IN03"
        if "bctc" in low or "tndn" in low or "_03_tndn" in low:
            return "IN04"
        if "tncn" in low or "qtt_tncn" in low or "_05_qtt" in low:
            return "IN05"
        if "thuyet_minh" in low or low.endswith(".pdf"):
            return "Khác"
        return "Khác"
    if "1.2. hoa don" in low:
        return "IN01"
    if "1.3. nghia vu" in low:
        return "IN14"
    if "2.5. bang ke" in low:
        return "IN02"
    if "2.1." in low:
        if "bcth" in low or "bao_cao" in low or "bctc" in low or "tndn" in low or low.endswith(".xml") or "thuyet_minh" in low:
            return "IN04" if (low.endswith(".xml")) else "Khác"
        if "tien_mat" in low or "quy_tien_mat" in low:
            return "IN10"
        if "gui_ngan_hang" in low or "_tien_gui" in low:
            return "IN11"
        if "so_chi_tiet_ban_hang" in low:
            return "IN13"
        if "nhat_ky" in low or "so_cai" in low or "can_doi" in low or "cong_no" in low or "chi_tiet_mua" in low:
            return "IN08"
        return "IN08"
    if "2.2." in low:
        return "IN09"
    if "3.2." in low and "danh ba" in low:
        return "IN07"
    if low.startswith("3.") or "3. du lieu" in low:
        return "Khác"
    return "Khác"


def loai_nguon(rel: str) -> str:
    r = rel.replace("\\", "/")
    if r.startswith("1. DU LIEU"):
        return "CQT"
    if r.startswith("2. HO SO"):
        return "DN"
    if r.startswith("3. DU LIEU"):
        return "Tra cứu/bổ sung"
    return "Khác (bản làm việc)"


def list_sources():
    files = []
    for p in sorted(RAW.rglob("*")):
        if not p.is_file():
            continue
        rel = str(p.relative_to(RAW)).replace("\\", "/")
        top = rel.split("/")[0]
        if top in SKIP_TOP:
            files.append((rel, p, "Bỏ qua: bản làm việc của cán bộ, không phải nguồn"))
            continue
        if top in OLD_TOP:
            files.append((rel, p, "Kết quả cũ, không phải nguồn"))
            continue
        files.append((rel, p, ""))
    return files


def count_rows(p: Path) -> int:
    ext = p.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            n = 0
            for ws in wb.worksheets:
                n += sum(1 for r in ws.iter_rows(values_only=True) if any(v not in (None, "") for v in r))
            return n
        except Exception:
            return -1
    if ext == ".xls":
        conv = XLS2 / (str(p.relative_to(RAW)).replace("/", "_").replace("\\", "_") + "x")
        return count_rows(conv) if conv.exists() else -1
    return 0


def xls_copy(rel: str, p: Path) -> Path:
    if p.suffix.lower() == ".xls":
        return XLS2 / (rel.replace("/", "_").replace("\\", "_") + "x")
    return p


def write_table(ws, header_row: int, rows: list[dict]):
    """Ghi bảng theo tên cột ở header_row; xóa dòng ví dụ; giữ tiêu đề."""
    hdr = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v not in (None, ""):
            hdr[str(v).strip()] = c
    # xóa dòng ví dụ (dòng ngay dưới tiêu đề)
    if ws.max_row > header_row:
        ws.delete_rows(header_row + 1, ws.max_row - header_row)
    for i, row in enumerate(rows, start=header_row + 1):
        for k, v in row.items():
            c = hdr.get(k)
            if c is None:
                continue
            cell = ws.cell(i, c, v)
            cell.font = FONT
            if isinstance(v, dt.datetime) or isinstance(v, dt.date):
                cell.number_format = "dd/mm/yyyy"
            elif isinstance(v, (int, float)):
                cell.number_format = "#,##0" if float(v).is_integer() else "#,##0.00"


def fill_placeholders(ws, mapping: dict):
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                s = cell.value
                for k, v in mapping.items():
                    s = s.replace(k, v)
                if s != cell.value:
                    cell.value = s


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    srcs = list_sources()

    # ---------- IN00: manifest ----------
    manifest = []
    n = 0
    for rel, p, note in srcs:
        n += 1
        ma_in = "Khác" if note else map_in(rel)
        if rel.startswith("0. BIEN") or rel.startswith("4. KET"):
            ma_in = "Khác"
        dinh_dang = p.suffix.lower().lstrip(".") or "khác"
        mtime = dt.datetime.fromtimestamp(p.stat().st_mtime).date()
        rows_read = count_rows(p) if not note else 0
        status = "Đã ghi nhận" if not note else note
        if not note and ma_in in ("IN08", "IN09", "IN10", "IN11", "IN13", "IN12", "IN07", "IN14", "IN02", "IN01", "IN03", "IN04", "IN05"):
            status = "Đã ghi nhận"
        manifest.append({
            "Ma_nguon": f"N{n:03d}",
            "Ma_IN": ma_in,
            "Loai_nguon": loai_nguon(rel),
            "Dinh_dang": dinh_dang,
            "Ngay_nhan": mtime,
            "Ky_tu": "",
            "Ky_den": "",
            "Ma_bam": sha(p),
            "Ban_bo_sung": "Có" if "bo sung" in rel.lower() or "bổ sung" in rel.lower() else "Không",
            "La_ban_moi_nhat": "",
            "So_dong_doc": rows_read if rows_read >= 0 else 0,
            "So_dong_loi": 0,
            "Xu_ly_nguon": status,
            "Ghi_chu": "Chưa bóc chi tiết" if (ma_in in ("IN08", "IN09", "IN10", "IN11", "IN12", "IN13") and not note) else "",
            "File_nguon": rel,
        })
    cqt_man = [m for m in manifest if m["Loai_nguon"] != "DN" and not m["Xu_ly_nguon"].startswith(("Bỏ", "Kết"))]
    dn_man = [m for m in manifest if m["Loai_nguon"] == "DN"]
    print("manifest total", len(manifest), "CQT", len(cqt_man), "DN", len(dn_man))
    return manifest, cqt_man, dn_man


if __name__ == "__main__":
    main()
