"""Sửa IN02 (bảng kê) của KQ1.2 v2: đọc đúng doanh số, đủ sheet mua vào 2025, đối chiếu dòng tổng nguồn."""
import re
import sys
import datetime as dt
from pathlib import Path
import openpyxl

SCR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(SCR))
import build_gd1 as b  # noqa: E402
import build_gd1b as p  # noqa: E402

KQ12 = b.OUT / "KQ1.2_Kiem_ke_ho_so_NNT_3603403068_2024-2025_v2.xlsx"
KQ13 = b.OUT / "KQ1.3_Danh_gia_ho_so_3603403068_2024-2025_v2.xlsx"


def idx(hdr, *starts):
    for s in starts:
        for k, i in hdr.items():
            if k.startswith(s):
                return i
    return None


def main():
    rows, checks = [], []
    files = [f for f in sorted(b.XLS2.glob("*Bang_ke_hoa_don*"))]
    assert len(files) == 2, files
    for f in files:
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        for ws in wb.worksheets:
            t = ws.title.lower()
            chieu = "MUA" if ("mua" in t or "vào" in t) and "bán" not in t else ("BAN" if "bán" in t else None)
            assert chieu, ws.title
            hdr, nhom, n0, s_gt, s_thue, tot = None, "", len(rows), 0.0, 0.0, None
            for r in ws.iter_rows(values_only=True):
                first = str(r[0] or "").strip() if r else ""
                if hdr is None:
                    cells = [str(x).strip() if x is not None else "" for x in r]
                    if any(c.startswith("Số hóa đơn") for c in cells):
                        hdr = {c: i for i, c in enumerate(cells) if c}
                        c_so, c_ngay = idx(hdr, "Số hóa đơn"), idx(hdr, "Ngày hóa đơn")
                        c_ten = idx(hdr, "Tên người mua", "Tên người bán")
                        c_mst = idx(hdr, "Mã số thuế người")
                        c_mh = idx(hdr, "Mặt hàng")
                        c_gt = idx(hdr, "Doanh số", "Giá trị HHDV")
                        c_ts = idx(hdr, "Thuế suất")
                        c_th = idx(hdr, "Thuế GTGT")
                        assert None not in (c_so, c_ngay, c_ten, c_mst, c_gt, c_th), hdr
                    continue
                if first.startswith("Nhóm"):
                    nhom = first
                    continue
                if first.startswith("Tổng cộng"):
                    tot = (float(r[c_gt] or 0), float(r[c_th] or 0))
                    continue
                if first.startswith("Cộng"):
                    continue
                ngay = r[c_ngay]
                if isinstance(ngay, str):
                    try:
                        ngay = dt.datetime.strptime(ngay.strip()[:10], "%d/%m/%Y")
                    except ValueError:
                        ngay = None
                if not isinstance(ngay, dt.datetime):
                    continue
                gt = float(r[c_gt] or 0)
                thue = float(r[c_th] or 0)
                so = str(int(r[c_so])) if isinstance(r[c_so], float) else str(r[c_so]).strip()
                mst = str(r[c_mst]).strip() if r[c_mst] is not None else ""
                s_gt += gt
                s_thue += thue
                rows.append({
                    "Chieu": chieu, "Nam": ngay.year, "Quy": (ngay.month - 1) // 3 + 1, "Thang": ngay.month,
                    "Ky_hieu_HD": None, "So_HD": so, "Ngay_HD": ngay.date(), "MST_goc": mst,
                    "MST_chuan": p.mst_chuan(mst), "Ten_DoiTac": r[c_ten], "Mat_hang": r[c_mh] if c_mh is not None else None,
                    "DVT": None, "So_luong": None, "GT_chua_thue": gt, "Thue_suat": r[c_ts] if c_ts is not None else None,
                    "Thue_GTGT": thue, "Tong_tien": gt + thue, "Nhom_HHDV": nhom, "Da_loc_tong_cong": "Có",
                    "Tinh_vao_tong": "Có", "Trang_thai_DC": "CHI_CO_BK",
                    "BT6_ghi_chu": "Dòng bảng kê không có số hóa đơn" if so in ("", "None") else (
                        "MST chuẩn hóa (9 số thêm 0)" if len(re.sub(r"\D", "", mst)) == 9 else None),
                    "Khoa_DC": f"|{so}|{p.mst_chuan(mst)}",
                    "File_nguon": f.name.split("Bang ke mua vao ban ra_")[-1] + f" [{ws.title}]",
                })
            checks.append((f.name[-18:], ws.title, chieu, len(rows) - n0, s_gt, s_thue, tot))
    ok = True
    for c in checks:
        diff = None if c[6] is None else (round(c[4] - c[6][0]), round(c[5] - c[6][1]))
        ok &= diff == (0, 0)
        print(c[1], c[2], "dong", c[3], "GT", f"{c[4]:,.0f}", "thue", f"{c[5]:,.0f}", "chenh dong tong:", diff)
    if not ok:
        raise SystemExit("Không khớp dòng tổng nguồn, không ghi file")
    if "--write" not in sys.argv:
        print("DRY-RUN", len(rows))
        return
    wb = openpyxl.load_workbook(KQ12)
    b.write_table(wb["IN02_BangKe"], 2, rows)
    wb.save(KQ12)
    w3 = openpyxl.load_workbook(KQ13)
    s = w3["KQ1_Kiem_ke"]
    assert s["B11"].value == "IN02"
    s["I11"] = len(rows)
    s["M11"] = f"{len(rows)} dòng bảng kê 2024-2025, khớp dòng tổng cộng từng sheet nguồn"
    w3.save(KQ13)
    print("Đã ghi IN02:", len(rows), "dòng")


main()
