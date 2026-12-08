"""Dồn cột 2020 vào giữa 2019 và 2021 trên KQKDSXKD; sửa So sánh DThu,.

KQKD đã trỏ H-S theo cột, sau khi dồn số sẽ ra 2014-2025 liên tục.
"""
from __future__ import annotations

import shutil
import sys
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding="utf-8")

BANG = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH"
    r"\THANH_THANH_PHUONG_3600840461\0. BIEN BAN\Bang tinh.xlsx"
)
VAULT = Path(
    r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế"
    r"\ket-qua\THANH_THANH_PHUONG_3600840461"
)
SAO = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH"
    r"\THANH_THANH_PHUONG_3600840461\7. Sao luu tong hop\Bang tinh.xlsx"
)
FONT_B = Font(name="Times New Roman", bold=True)
FONT = Font(name="Times New Roman")


def copy_cell(src, dest):
    dest.value = src.value
    if src.has_style:
        dest.font = copy(src.font)
        dest.border = copy(src.border)
        dest.fill = copy(src.fill)
        dest.number_format = src.number_format
        dest.protection = copy(src.protection)
        dest.alignment = copy(src.alignment)


def main():
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BANG.with_name(f"Bang tinh_backup_before_don_cot_{stamp}.xlsx")
    shutil.copy2(BANG, backup)
    wb = load_workbook(BANG)
    ws = wb["KQKDSXKD"]
    bc = [
        "# Báo cáo dồn cột KQKDSXKD 2020 giữa 2019 và 2021",
        "",
        f"Ngày chạy: {datetime.now():%d/%m/%Y %H:%M}.",
        f"Sao lưu: `{backup.name}`.",
        "",
    ]

    truoc = [ws.cell(11, c).value for c in range(8, 20)]
    bc.append("Trước: " + " ".join(str(x) for x in truoc))

    # Snapshot giá trị dòng 12-31, cột N-S (14-19)
    snap = {}
    for c in range(14, 20):
        snap[c] = {r: (ws.cell(r, c), None) for r in range(12, 32)}
        for r in range(12, 32):
            cell = ws.cell(r, c)
            snap[c][r] = cell

    # Cột mới: N=cũ S (2020), O=cũ N (2021), ..., S=cũ R (2025)
    # old -> new: 19->14, 14->15, 15->16, 16->17, 17->18, 18->19
    mapping = {19: 14, 14: 15, 15: 16, 16: 17, 17: 18, 18: 19}
    # copy vào bộ nhớ trước khi ghi
    payload = {}
    for old, new in mapping.items():
        payload[new] = {}
        for r in range(12, 32):
            src = ws.cell(r, old)
            payload[new][r] = {
                "value": src.value,
                "font": copy(src.font) if src.has_style else FONT,
                "border": copy(src.border) if src.has_style else None,
                "fill": copy(src.fill) if src.has_style else None,
                "nf": src.number_format,
                "align": copy(src.alignment) if src.has_style else None,
            }
    for new, rows in payload.items():
        for r, meta in rows.items():
            dest = ws.cell(r, new)
            dest.value = meta["value"]
            dest.font = meta["font"]
            if meta["border"] is not None:
                dest.border = meta["border"]
            if meta["fill"] is not None:
                dest.fill = meta["fill"]
            dest.number_format = meta["nf"]
            if meta["align"] is not None:
                dest.alignment = meta["align"]

    for i, y in enumerate(range(2020, 2026)):
        cell = ws.cell(11, 14 + i)
        cell.value = y
        cell.font = FONT_B

    # Q53, R53 thiếu công thức CPBH (các năm khác = cột20)
    for c, col in ((17, "Q"), (18, "R")):
        if ws.cell(53, c).value is None:
            ws.cell(53, c).value = f"={col}20"
            ws.cell(53, c).font = FONT

    sau = [ws.cell(11, c).value for c in range(8, 20)]
    bc.append("Sau:    " + " ".join(str(x) for x in sau))
    bc.append(
        f"N12 (2020 DT) = {ws.cell(12, 14).value:,.0f}; "
        f"S12 (2025 DT) = {ws.cell(12, 19).value:,.0f}; "
        f"N30 (2020.70) = {ws.cell(30, 14).value:,.0f}."
    )

    # --- So sánh DThu, ---
    d = wb["So sánh DThu,"]
    sua = []

    def setf(coord, formula, ly_do):
        cu = d[coord].value
        if cu != formula:
            d[coord].value = formula
            d[coord].font = FONT
            sua.append(f"{coord}: {cu} → {formula} ({ly_do})")

    # 2017-2019 giữ nguyên (K/L/M)
    # 2020 hàng 8
    setf("C8", "=KQKDSXKD!N12", "2020 doanh thu, trước thiếu")
    setf("D8", "=KQKDSXKD!N13", "2020 giảm trừ")
    setf("E8", "=KQKD!I14", "2020 thu nhập khác = KQKD cột I sau dồn")
    setf("F8", "=C8-D8+E8", "2020 DT TNDN cùng hàng")
    if d["H8"].value is None and d["G8"].value:
        setf("H8", "=G8-F8", "2020 chênh lệch GTGT-TNDN")
    if d["J8"].value is None and d["I8"].value:
        setf("J8", "=I8-H8", "2020 chênh lệch HĐĐT")

    # 2021 hàng 9
    setf("C9", "=KQKDSXKD!O12", "2021 DT")
    setf("D9", "=KQKDSXKD!O13", "2021 giảm trừ")
    setf("E9", "=KQKD!J14", "2021 thu nhập khác")
    setf("F9", "=C9-D9+E9", "cùng hàng, trước lấy D8/E8")
    setf("H9", "=G9-F9", "cùng hàng, trước G8-F9")
    setf("J9", "=I9-H9", "cùng hàng, trước I8-H9")

    # 2022 hàng 10
    setf("C10", "=KQKDSXKD!P12", "2022 DT")
    setf("D10", "=KQKDSXKD!P13", "2022 giảm trừ, trước thiếu")
    setf("E10", "=KQKD!K14", "2022 thu nhập khác, trước thiếu")
    setf("F10", "=C10-D10+E10", "cùng hàng, trước D9/E9")
    setf("J10", "=I10-H10", "cùng hàng, trước I9-H10")

    # 2023 hàng 11
    setf("C11", "=KQKDSXKD!Q12", "2023 DT")
    setf("D11", "=KQKDSXKD!Q13", "2023 giảm trừ")
    setf("E11", "=KQKD!L14", "2023 thu nhập khác")

    # 2024 hàng 12
    setf("C12", "=KQKDSXKD!R12", "2024 DT")
    setf("D12", "=KQKDSXKD!R13", "2024 giảm trừ")
    setf("E12", "=KQKD!M14", "2024 thu nhập khác")

    # 2025 hàng 13
    setf("B13", "=KQKDSXKD!S11", "năm 2025 theo tiêu đề S")
    setf("C13", "=KQKDSXKD!S12", "2025 DT, trước KQKD!M3")
    setf("D13", "=KQKDSXKD!S13", "2025 giảm trừ")
    setf("E13", "=KQKD!N14", "2025 thu nhập khác")

    bc += ["", "## So sánh DThu, đã sửa", ""] + [f"- {x}" for x in sua]

    # KQKD: công thức đã trỏ H-S; kiểm tra chuỗi năm
    k = wb["KQKD"]
    bc += [
        "",
        "## KQKD",
        "",
        "- Cột C-N = `KQKDSXKD!H-S`. Sau dồn cột, năm trên KQKD là 2014-2025 liên tục, không đổi chữ công thức.",
        f"- Hàng 2 (tiêu đề năm) I2={k['I2'].value}, N2={k['N2'].value} (sẽ ra 2020 và 2025 khi Excel tính).",
        "- Hàng 18 điều chỉnh tăng/giảm đã trỏ N30-S30 nên nhận chỉ tiêu 70 vừa điền.",
    ]

    wb.save(BANG)
    SAO.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, SAO)
    VAULT.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, VAULT / "Bang tinh.xlsx")
    bao = VAULT / "Bang_tinh_don_cot_KQKDSXKD_2020_bao_cao.md"
    bao.write_text("\n".join(bc) + "\n", encoding="utf-8")
    print("\n".join(bc))
    print("BACKUP", backup)
    print("SAVED", BANG)


if __name__ == "__main__":
    main()
