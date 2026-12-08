"""Điền sheet KQKDSXKD từ tờ khai QTT TNDN 2020-2025 cho Thanh Thanh Phương.

Giữ cột N-R = 2021-2025 (sheet khác đang trỏ N = 2021).
Cột S đang ghi 2026 trống: đổi thành 2020 và nạp số TNDN.
Chỉ tiêu 70/71 lấy tờ khai TNDN (sheet đang để 0).
51, 52, 60 lấy BCTC. Không ghi đè 01-60 các năm đã khớp.
"""
from __future__ import annotations

import hashlib
import glob
import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

sys.path.insert(
    0,
    r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep",
)
from dien_bang_tinh import (  # noqa: E402
    CHI_BCTC,
    ban_hieu_luc,
    doc_xml,
    kqkd_tu_bctc,
    kqkd_tu_tndn,
)

sys.stdout.reconfigure(encoding="utf-8")

GOC = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH"
    r"\THANH_THANH_PHUONG_3600840461"
)
BANG = GOC / "0. BIEN BAN" / "Bang tinh.xlsx"
MST = "3600840461"
XML_DIR = GOC / "1. DU LIEU THO NGANH THUE" / "1.1. To khai XML"
VAULT = Path(
    r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế"
    r"\ket-qua\THANH_THANH_PHUONG_3600840461"
)
FONT = Font(name="Times New Roman")
HANG = {
    "01": 12, "02": 13, "10": 14, "11": 15, "20": 16, "21": 17, "22": 18,
    "23": 19, "25": 20, "26": 21, "30": 22, "31": 23, "32": 24, "40": 25,
    "50": 26, "51": 27, "52": 28, "60": 29, "70": 30, "71": 31,
}
# Năm 2021-2025 đã nằm N-R; 2020 vào S.
COL_NAM = {2021: 14, 2022: 15, 2023: 16, 2024: 17, 2025: 18, 2020: 19}


def quet_xml():
    seen, recs = set(), []
    for f in sorted(glob.glob(str(XML_DIR / "*"))):
        p = Path(f)
        if not p.is_file() or not p.name.lower().endswith(".xml"):
            continue
        h = hashlib.sha256(p.read_bytes()).hexdigest()
        if h in seen:
            continue
        seen.add(h)
        r = doc_xml(p)
        if r and (not r["mst"] or r["mst"].startswith(MST)):
            recs.append(r)
    tndn = ban_hieu_luc([r for r in recs if r["kind"] == "tndn"], lambda r: r["nam"])
    bctc = ban_hieu_luc([r for r in recs if r["kind"] == "bctc"], lambda r: r["nam"])
    tndn_all = [r for r in recs if r["kind"] == "tndn"]
    return tndn, bctc, tndn_all


def so_lieu(tndn_r, bctc_r):
    data, cb = kqkd_tu_tndn(tndn_r)
    kq_b = kqkd_tu_bctc(bctc_r["kq"]) if bctc_r else {}
    for m in CHI_BCTC:
        if m in kq_b:
            data[m] = kq_b[m]
    data["20"] = data.get("01", 0) - data.get("02", 0) - data.get("11", 0)
    data.pop("C3", None)
    return data, cb, kq_b


def put(ws, r, c, val, mau=None):
    cell = ws.cell(r, c)
    cell.value = val
    cell.font = FONT
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if isinstance(val, (int, float)):
        cell.number_format = "#,##0"
    if mau is not None:
        cell.fill = mau


def main():
    tndn, bctc, tndn_all = quet_xml()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BANG.with_name(f"Bang tinh_backup_before_kqkdsxkd_{stamp}.xlsx")
    shutil.copy2(BANG, backup)

    wb = load_workbook(BANG)
    ws = wb["KQKDSXKD"]
    bc = [
        "# Báo cáo điền KQKDSXKD từ tờ khai TNDN - CÔNG TY TNHH THANH THANH PHƯƠNG (3600840461)",
        "",
        f"Ngày chạy: {datetime.now():%d/%m/%Y %H:%M}. Kỳ: 2020-2025.",
        f"File: `0. BIEN BAN/Bang tinh.xlsx`. Sao lưu: `{backup.name}`.",
        "",
        "## Nguồn tờ khai hiệu lực",
        "",
    ]
    for y in range(2020, 2026):
        r = tndn[y]
        bc.append(
            f"- {y}: {r['file']} (loại {r['loai']}, lần {r['so_lan']}, "
            f"form {r['form']}, lập {r['ngay_lap']}); BCTC {bctc[y]['file']}."
        )

    # 2024 chính vs bổ sung
    chinh_2024 = next(r for r in tndn_all if r["nam"] == 2024 and r["loai"].upper() == "C")
    d_chinh, _, _ = so_lieu(chinh_2024, bctc[2024])
    d_bo, _, _ = so_lieu(tndn[2024], bctc[2024])

    lech = []
    ghi = []
    for y in range(2020, 2026):
        col = COL_NAM[y]
        data, cb, kq_b = so_lieu(tndn[y], bctc[y])
        nam_tren_sheet = ws.cell(11, col).value
        if y == 2020:
            ws.cell(11, col).value = 2020
            ws.cell(11, col).font = Font(name="Times New Roman", bold=True)
            ghi.append(f"Cột {get_column_letter(col)}: đổi tiêu đề {nam_tren_sheet} → 2020")
            for m, row in HANG.items():
                if m in data:
                    put(ws, row, col, data[m])
            ghi.append(
                f"2020: nạp đủ chỉ tiêu từ TNDN + BCTC (01={data['01']:,.0f}, "
                f"50={data['50']:,.0f}, 70={data['70']:,.0f})"
            )
            if cb:
                ghi.extend(f"2020 cảnh báo: {x}" for x in cb)
            continue

        # 2021-2025: đối chiếu, chỉ ghi 70/71 nếu lệch
        for m, row in HANG.items():
            sv = ws.cell(row, col).value
            tv = data.get(m)
            if tv is None:
                continue
            try:
                sn = float(sv) if isinstance(sv, (int, float)) else None
            except (TypeError, ValueError):
                sn = None
            if m in ("70", "71"):
                if sn is None or abs(sn - tv) > 1:
                    put(ws, row, col, tv)
                    lech.append(
                        f"{y} chỉ tiêu {m}: sheet {sv} → tờ khai {tv:,.0f} "
                        f"(đã ghi lại)"
                    )
                continue
            if m == "20":
                continue  # công thức/giá trị suy ra 10-11, không phải ô TNDN
            if sn is None:
                lech.append(f"{y} chỉ tiêu {m}: sheet trống, tờ khai {tv:,.0f} (chưa ghi đè)")
            elif abs(sn - tv) > 1:
                nguon = "BCTC" if m in CHI_BCTC else "TNDN"
                if m == "23" and y == 2025:
                    lech.append(
                        f"{y} chỉ tiêu 23 (chi phí lãi vay): sheet/BCTC {sn:,.0f}, "
                        f"PL 03-1A tờ khai TNDN = {tv:,.0f}. Giữ số BCTC trên sheet "
                        f"(tờ khai có 22 = {data.get('22', 0):,.0f} nhưng không ghi "
                        f"'trong đó lãi vay')."
                    )
                else:
                    lech.append(
                        f"{y} chỉ tiêu {m}: sheet {sn:,.0f} khác {nguon} {tv:,.0f} "
                        f"(lệch {sn - tv:,.0f}) - giữ sheet, chưa ghi đè"
                    )

    # S32 đang =S27+S30-S31 (ô thuế) khác các năm =S26+S30-S31
    if str(ws.cell(32, 19).value or "") != "=S26+S30-S31":
        cu = ws.cell(32, 19).value
        ws.cell(32, 19).value = "=S26+S30-S31"
        ghi.append(f"S32: {cu} → =S26+S30-S31 (cùng công thức các năm khác)")

    wb.save(BANG)

    sao = GOC / "7. Sao luu tong hop" / "Bang tinh.xlsx"
    sao.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, sao)
    VAULT.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, VAULT / "Bang tinh.xlsx")

    bc += ["", "## Đã ghi", ""] + [f"- {x}" for x in ghi]
    bc += ["", "## Số liệu sai khác / đã chỉnh", ""]
    bc += [f"- {x}" for x in lech] or ["- Không lệch sau khi điền 70/71 và năm 2020."]
    bc += [
        "",
        "## Ghi chú 2024 chính thức vs bổ sung",
        "",
        f"- Tờ khai chính thức (07/03/2025) chỉ tiêu 50 = {d_chinh['50']:,.0f}.",
        f"- Tờ khai bổ sung lần 1 (01/08/2025) chỉ tiêu 50 = {d_bo['50']:,.0f}.",
        "- Sheet đang và tiếp tục dùng bản bổ sung (cùng ngày BCTC lần 2).",
        "",
        "## Không có chỗ trên sheet",
        "",
        f"- C3 chuyển lỗ 2025 trên tờ khai TNDN = {tndn[2025]['chinh'].get('C3', 0):,.0f}. "
        "Sheet KQKDSXKD này không có dòng C3 (max row 64).",
        "- Không dịch cột N-R: sheet `So sánh DThu,` và `KQKD` đang trỏ N = 2021.",
        "",
        f"Đã lưu: {BANG}",
        f"Sao lưu: {backup}",
        f"Bản vault: {VAULT / 'Bang tinh.xlsx'}",
    ]
    bao = VAULT / "Bang_tinh_KQKDSXKD_TNDN_2020-2025_bao_cao.md"
    bao.write_text("\n".join(bc) + "\n", encoding="utf-8")
    print("\n".join(bc))
    print("BACKUP", backup)
    print("SAVED", BANG)


if __name__ == "__main__":
    main()
