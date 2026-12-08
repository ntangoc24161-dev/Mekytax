# -*- coding: utf-8 -*-
"""Điền sheet 'CĐKT ' 2020-2025 từ BCTC; chốt khấu hao 2025 vào EBITDA."""
from __future__ import annotations

import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, str(Path(__file__).resolve().parent))
from dien_cdkt_ebitda_2020_2025 import (  # noqa: E402
    BANG,
    COL0,
    FONT,
    FONT_B,
    FONT_NOTE,
    NF,
    SAO,
    TT200_MAP,
    VAULT,
    YEARS,
    apply_style,
    load_bctc,
    lp,
    map_cdkt,
    snap_style,
)

KH_2025 = 27_258_812
KH_FILE = "Khau hao TSCD thanh phuong 2025.xls"
KH_NOTE = (
    f"{KH_2025:,.0f} · sổ 214 `{KH_FILE}` (2.4. Lao dong - Tien luong - TSCD): "
    "T01-T02 = 11.097.841 (xe Ford + điều hòa); T03-T12 = 506.313 (chỉ điều hòa, "
    "xe thanh lý sau T02). HM cuối T12 = 20.252.520 khớp BCTC 223."
)


def dien_cdkt_space(ws, best, bc: list) -> None:
    nam_truoc = [ws.cell(11, c).value for c in range(COL0, COL0 + 6)]
    bc.append("Năm trước (J-O): " + " ".join(str(x) for x in nam_truoc))

    snap = {}
    style_ref = None
    for r in range(11, 110):
        snap[r] = {}
        for c in range(COL0, COL0 + 6):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell):
                snap[r][c] = {"value": None, "style": None}
            else:
                st = snap_style(cell)
                snap[r][c] = {"value": cell.value, "style": st}
                if st and isinstance(cell.value, (int, float)) and cell.value not in (0, 0.0):
                    if style_ref is None:
                        style_ref = st

    # old L,M,N,O (2021-2024) -> K,L,M,N ; J=2020 BCTC ; O=2025 BCTC
    # col 12,13,14,15 -> 11,12,13,14
    old_to_new = {12: 11, 13: 12, 14: 13, 15: 14}

    hang_ma = {}
    for r in range(12, 110):
        ma = ws.cell(r, 8).value
        if ma is None:
            continue
        ma = str(ma).strip()
        if ma.isdigit():
            hang_ma[ma] = r

    for r in range(11, 110):
        ma = ws.cell(r, 8).value
        ma = str(ma).strip() if ma is not None else ""
        if r == 11:
            for i, y in enumerate(YEARS):
                cell = ws.cell(11, COL0 + i)
                if isinstance(cell, MergedCell):
                    continue
                apply_style(cell, snap[11][COL0 + 2]["style"] or snap[11][COL0]["style"], y)
                cell.font = FONT_B
                cell.alignment = Alignment(horizontal="center", vertical="center")
            continue

        for old, new in old_to_new.items():
            cell = ws.cell(r, new)
            if isinstance(cell, MergedCell):
                continue
            meta = snap[r][old]
            apply_style(cell, meta["style"] or style_ref, meta["value"])

        if ma in TT200_MAP:
            mapped0 = map_cdkt(best[2020]["cuoi"])[ma]
            mapped5 = map_cdkt(best[2025]["cuoi"])[ma]
            st = snap[r][12]["style"] or style_ref
            cell_j = ws.cell(r, COL0)
            cell_o = ws.cell(r, COL0 + 5)
            if not isinstance(cell_j, MergedCell):
                apply_style(cell_j, st, mapped0, nf=NF)
            if not isinstance(cell_o, MergedCell):
                apply_style(cell_o, st, mapped5, nf=NF)

    nam_sau = [ws.cell(11, c).value for c in range(COL0, COL0 + 6)]
    bc.append("Năm sau (J-O): " + " ".join(str(x) for x in nam_sau))
    bc.append("- Cột 2018 (toàn 0) đã thay bằng 2020. Cột 2020 trống cũ thành 2021 (dồn).")
    bc.append("- Cột P-U (% dọc/ngang 2019-2023) giữ nguyên, không tính lại lượt này.")

    bc += ["", "### Đối chiếu CĐKT  với BCTC SoCuoiNam", ""]
    diffs = []
    for y in YEARS:
        mapped = map_cdkt(best[y]["cuoi"])
        col = COL0 + (y - 2020)
        lech, khop = [], 0
        for ma, r in hang_ma.items():
            if ma not in mapped:
                continue
            cell = ws.cell(r, col)
            cur = None if isinstance(cell, MergedCell) else cell.value
            exp = mapped[ma]
            try:
                same = abs(float(cur or 0) - float(exp)) < 0.5
            except (TypeError, ValueError):
                same = False
            if same:
                khop += 1
            else:
                lech.append(f"{ma}: sheet={cur} BCTC={exp:,.0f}")
        if lech:
            diffs.append(y)
            bc.append(f"- **{y}** lệch {len(lech)}: " + "; ".join(lech[:8]))
        else:
            bc.append(f"- {y} `{best[y]['file']}`: khớp {khop} chỉ tiêu.")
    if not diffs:
        bc.append("Không có lệch CĐKT  2020-2025 so với BCTC SoCuoiNam.")


def chot_ebitda(ws, bc: list) -> None:
    ws["A3"] = (
        "LN HĐKD = KQKDSXKD mã 30; lãi vay = mã 23; lãi tiền gửi = mã 21. "
        "Khấu hao 2020-2022: LCTT GT ct02. 2023-2024: delta HM 223 (NG không đổi). "
        f"2025: sổ 214 `{KH_FILE}` = {KH_2025:,.0f} (xe thanh lý sau T02)."
    )
    ws["A3"].font = FONT_NOTE
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="center")

    ws["H10"] = KH_2025
    ws["H10"].font = FONT
    ws["H10"].number_format = NF
    ws["H10"].comment = Comment(
        f"Sổ 214 2025: T01-T02 11,097,841 x 2 + T03-T12 506,313 x 10 = {KH_2025:,.0f}. "
        "HM T12 = 20,252,520 khớp BCTC 223.",
        "Javis",
    )

    ws["B25"] = KH_NOTE
    ws["B25"].font = FONT_NOTE
    ws["B25"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[25].height = 36

    ln25 = -46_936_902
    lv25 = 160_083_570
    tg25 = 8_041
    ebitda25 = ln25 + KH_2025 + lv25 - tg25
    bc += [
        "",
        "### EBITDA 2025 đã chốt khấu hao",
        "",
        f"- Khấu hao 2025 = **{KH_2025:,.0f}** (sổ `{KH_FILE}`).",
        f"- Preview 2025: LN 30 = {ln25:,.0f} + KH {KH_2025:,.0f} + lãi vay {lv25:,.0f} "
        f"- lãi TG {tg25:,.0f} = EBITDA {ebitda25:,.0f}; trần 30% = {ebitda25 * 0.3:,.1f}.",
        "- Công thức hàng 9/11/12 vẫn trỏ KQKDSXKD; mở Excel để máy tính.",
        "- T12 sổ 214: NG 36.454.545, HM 20.252.520, GTCL 16.202.025 khớp CDKT/BCTC 2025.",
    ]


def main():
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BANG.with_name(f"Bang tinh_backup_before_cdkt_space_{stamp}.xlsx")
    shutil.copy2(BANG, backup)
    best = load_bctc()
    missing = [y for y in YEARS if y not in best]
    if missing:
        raise SystemExit(f"Thiếu BCTC {missing}")

    wb = load_workbook(lp(BANG))
    name = [n for n in wb.sheetnames if "CĐKT" in n][0]
    bc = [
        "# Báo cáo điền sheet CĐKT  2020-2025 và chốt khấu hao EBITDA 2025",
        "",
        f"Ngày chạy: {datetime.now():%d/%m/%Y %H:%M} (Asia/Ho_Chi_Minh).",
        f"Sao lưu: `{backup.name}`.",
        f"Sheet đích: `{name}` (repr {name!r}).",
        "Nguồn CDKT: BCTC XML SoCuoiNam. Nguồn KH 2025: sổ 214 DN gửi.",
        "Không sửa KQKDSXKD 2015-2019, không sửa DTCHEP, không viết lại từ PHOI.",
        "",
        "## CĐKT ",
        "",
    ]
    dien_cdkt_space(wb[name], best, bc)
    chot_ebitda(wb["EBITDA"], bc)

    wb.save(lp(BANG))
    SAO.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, SAO)
    VAULT.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, VAULT / "Bang tinh.xlsx")
    bao = VAULT / "Bang_tinh_CDKT_space_EBITDA_2025_bao_cao.md"
    bao.write_text("\n".join(bc) + "\n", encoding="utf-8")

    chk = load_workbook(lp(BANG), data_only=False)
    cd = chk[name]
    eb = chk["EBITDA"]
    print("\n".join(bc))
    print("BACKUP", backup)
    print("CĐKT years", [cd.cell(11, c).value for c in range(10, 16)])
    print("CĐKT J14", cd.cell(14, 10).value, "O14", cd.cell(14, 15).value)
    print("CĐKT J66", cd.cell(66, 10).value, "O66", cd.cell(66, 15).value)
    print("EBITDA H10", eb["H10"].value)
    print("SAVED", BANG)
    print("BAO", bao)


if __name__ == "__main__":
    main()
