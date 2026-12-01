"""Kiểm sổ TSCĐ và sổ công cụ dụng cụ (dạng bảng danh sách, ví dụ MISA). Chỉ nêu điểm CẦN XEM, không kết luận.

    python kiem_khau_hao.py --nam 2025 --tscd So_tai_san_co_dinh.xlsx [--ccdc So_CCDC.xlsx] [--tk214 136952628] [--khung MA_TS=E2]
"""
import argparse
import calendar
import csv
import datetime as dt
import re
import sys
import unicodedata
from pathlib import Path

NGUONG_TSCD = 30_000_000          # TT 45/2013 Điều 3
TRAN_OTO = 1_600_000_000          # TT 96/2015 Điều 4 (2.2.e); từ kỳ 2025: NĐ 320/2025 Điều 10 khoản 6
KY_CCDC_TOI_DA = 36               # TT 96/2015: phân bổ công cụ, dụng cụ tối đa 3 năm
SAI_SO = 1_000
KHUNG = Path(__file__).resolve().parents[1] / "references" / "khung-khau-hao.csv"


def chuan(s):
    s = unicodedata.normalize("NFD", str(s or "").lower().replace("đ", "d"))
    return " ".join("".join(c for c in s if not unicodedata.combining(c)).split())


def doc_dong(path):
    path = Path(path)
    if path.suffix.lower() == ".xls":
        import xlrd
        wb = xlrd.open_workbook(str(path))
        ws = wb.sheet_by_index(0)
        return [ws.row_values(i) for i in range(ws.nrows)]
    import openpyxl
    return [list(r) for r in openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)]


def doc_bang(rows, cot_ma, cot_so):
    """Tìm dòng tiêu đề có cột `cot_ma`, trả danh sách dict theo tên cột đã chuẩn hóa. Bỏ dòng tổng và dòng chữ ký (không có số ở cột `cot_so`)."""
    for h, r in enumerate(rows):
        ten = [chuan(x) for x in r]
        if chuan(cot_ma) in ten:
            break
    else:
        raise SystemExit(f"Không thấy cột '{cot_ma}'. Script chỉ đọc sổ dạng bảng danh sách; mẫu S21-DN phải xuất lại dạng bảng.")
    out = []
    for r in rows[h + 1:]:
        d = {k: v for k, v in zip(ten, r) if k}
        if d.get(chuan(cot_ma)) not in (None, "") and "tong cong" not in chuan(d.get(chuan(cot_ma))) and isinstance(d.get(chuan(cot_so)), (int, float)):
            out.append(d)
    return out


def so(v):
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^\d,\-.]", "", str(v or ""))
    if not s:
        return 0.0
    return float(s.replace(".", "").replace(",", "."))


def ngay(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(v or ""))
    return dt.date(int(m[3]), int(m[2]), int(m[1])) if m else None


def khau_hao_nam(gia_tri, so_thang, bat_dau, nam):
    """Đường thẳng theo ngày ở tháng đầu và tháng cuối; không vượt giá trị tính khấu hao."""
    if not (gia_tri and so_thang and bat_dau) or bat_dau.year > nam:
        return 0.0
    thang = gia_tri / so_thang
    n_dau = calendar.monthrange(bat_dau.year, bat_dau.month)[1]
    dau = thang * (n_dau - bat_dau.day + 1) / n_dau
    luy_ke, trong_nam, y, m = 0.0, 0.0, bat_dau.year, bat_dau.month
    while y <= nam and gia_tri - luy_ke > 0.5:
        muc = min(dau if (y, m) == (bat_dau.year, bat_dau.month) else thang, gia_tri - luy_ke)
        luy_ke += muc
        if y == nam:
            trong_nam += muc
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return trong_nam


def la_oto_den_9_cho(ten):
    t = chuan(ten)
    m = re.search(r"(\d+)\s*cho", t)
    return bool(re.search(r"\b(o ?to|xe)\b", t) and m and int(m[1]) <= 9)


def kiem_tscd(ds, nam, khung_gan=None, khung=None):
    kq, tong = [], 0.0
    for d in ds:
        ma, ten = d.get("ma tscd"), d.get("ten tscd")
        ng, gt = so(d.get("nguyen gia")), so(d.get("gia tri tinh kh")) or so(d.get("nguyen gia"))
        thang = so(d.get("thoi gian sd (thang)"))
        bd = ngay(d.get("ngay bat dau tinh kh"))
        hm = so(d.get("hao mon trong ky") or d.get("hao mon trong nam"))
        tong += hm
        tinh = khau_hao_nam(gt, thang, bd, nam)
        if not (thang and bd):
            kq.append(("KH01", ma, "Thiếu thời gian sử dụng hoặc ngày bắt đầu, không tính lại được"))
        elif abs(tinh - hm) > SAI_SO:
            kq.append(("KH01", ma, f"Khấu hao ghi {hm:,.0f}, tính lại đường thẳng {tinh:,.0f}, lệch {hm - tinh:+,.0f} (xem nâng cấp, tạm dừng, khấu hao nhanh, phương pháp khác)"))
        if 0 < ng < NGUONG_TSCD:
            kq.append(("KH02", ma, f"Nguyên giá {ng:,.0f} dưới 30 triệu nhưng ghi TSCĐ"))
        if la_oto_den_9_cho(ten) and ng > TRAN_OTO:
            vuot = hm * (ng - TRAN_OTO) / ng
            kq.append(("KH05", ma, f"Ô tô đến 9 chỗ nguyên giá {ng:,.0f}; khấu hao phần vượt 1,6 tỷ khoảng {vuot:,.0f} (trừ xe kinh doanh vận tải khách, du lịch)"))
        if khung_gan and ma in khung_gan:
            lo, hi, ten_khung = khung[khung_gan[ma]]
            if not lo <= thang / 12 <= hi:
                kq.append(("KH06", ma, f"Thời gian {thang / 12:g} năm ngoài khung {lo}-{hi} năm của '{ten_khung}' (hỏi phương án được duyệt)"))
    return kq, tong


def kiem_ccdc(ds):
    kq = []
    for d in ds:
        ma, ten = d.get("ma ccdc"), d.get("ten ccdc")
        gia = so(d.get("gia tri ccdc"))
        sl = so(d.get("sl ghi tang")) or 1
        ky = so(d.get("so ky phan bo"))
        if gia / sl >= NGUONG_TSCD:
            kq.append(("KH03", ma, f"{ten}: đơn giá {gia / sl:,.0f} từ 30 triệu nhưng ghi công cụ dụng cụ (xem có phải một tài sản đơn lẻ dùng trên 1 năm)"))
        if ky > KY_CCDC_TOI_DA:
            kq.append(("KH04", ma, f"{ten}: phân bổ {ky:g} kỳ, quá 36 tháng"))
    return kq


def doc_khung():
    with KHUNG.open(encoding="utf-8-sig") as f:
        return {r["ma"]: (int(r["toi_thieu_nam"]), int(r["toi_da_nam"]), r["loai_tai_san"]) for r in csv.DictReader(f)}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--nam", type=int, required=True)
    ap.add_argument("--tscd")
    ap.add_argument("--ccdc")
    ap.add_argument("--tk214", type=float, help="phát sinh Có TK 214 trong năm theo sổ cái")
    ap.add_argument("--khung", action="append", default=[], help="MÃ_TÀI_SẢN=MÃ_KHUNG, ví dụ XE01=D1")
    a = ap.parse_args(argv)
    if not (a.tscd or a.ccdc):
        ap.error("cần --tscd hoặc --ccdc")
    khung = doc_khung()
    gan = dict(x.split("=", 1) for x in a.khung)
    sai = [v for v in gan.values() if v not in khung]
    if sai:
        ap.error(f"mã khung không có: {sai}")
    kq = []
    if a.tscd:
        ds = doc_bang(doc_dong(a.tscd), "Mã TSCĐ", "Nguyên giá")
        k, tong = kiem_tscd(ds, a.nam, gan, khung)
        kq += k
        print(f"TSCĐ: {len(ds)} tài sản, hao mòn trong kỳ {tong:,.0f}")
        if a.tk214 is not None and abs(tong - a.tk214) > SAI_SO:
            kq.append(("KH07", "TK214", f"Sổ TSCĐ {tong:,.0f} khác phát sinh Có TK 214 {a.tk214:,.0f}"))
    if a.ccdc:
        ds = doc_bang(doc_dong(a.ccdc), "Mã CCDC", "Giá trị CCDC")
        kq += kiem_ccdc(ds)
        print(f"CCDC: {len(ds)} mục")
    print(f"Cần xem: {len(kq)}")
    for k in kq:
        print(" | ".join(str(x) for x in k))
    print("Đây là điểm cần xem, chưa phải kết luận. Không kiểm: tài sản không dùng cho kinh doanh, hồ sơ sở hữu, thông báo phương pháp khấu hao.")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
