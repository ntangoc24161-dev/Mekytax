# -*- coding: utf-8 -*-
"""Điền CDKT 2020-2025 từ BCTC SoCuoiNam và lập EBITDA 2020-2025.

Nguồn: XML BCTC hiệu lực (ban_hieu_luc). Không viết lại từ PHOI.
Không đụng KQKDSXKD 2015-2019, không sửa DTCHEP, không viết CĐKT (sheet khác).
"""
from __future__ import annotations

import glob
import hashlib
import shutil
import sys
import xml.etree.ElementTree as ET
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(
    0,
    r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep",
)
from dien_bang_tinh import ban_hieu_luc, doc_xml, first, ln, num, txt  # noqa: E402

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
XML_DIR = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH"
    r"\THANH_THANH_PHUONG_3600840461\1. DU LIEU THO NGANH THUE\1.1. To khai XML"
)
MST = "3600840461"
YEARS = list(range(2020, 2026))
COL0 = 10  # J
FONT = Font(name="Times New Roman")
FONT_B = Font(name="Times New Roman", bold=True)
FONT_NOTE = Font(name="Times New Roman", italic=True, size=10)
FILL_NOTE = PatternFill("solid", fgColor="FFF2CC")
NF = "#,##0"

# CDKT (PTDN01/TT133-rút) <- BCTC TT200 SoCuoiNam
# Đã khớp 2021-2025 đang nằm trên sheet.
TT200_MAP = {
    "110": ("110",),
    "120": ("120", "210"),
    "121": ("121",),
    "122": ("123", "255"),
    "123": ("128", "250"),
    "124": ("122", "229"),
    "130": ("130",),
    "131": ("131",),
    "132": ("132",),
    "133": ("134",),
    "134": ("136",),
    "135": ("139",),
    "136": ("137",),
    "140": ("140",),
    "141": ("141",),
    "142": ("149",),
    "150": ("220",),
    "151": ("222",),
    "152": ("223",),
    "160": ("230",),
    "161": ("231",),
    "162": ("232",),
    "170": ("240",),
    "180": ("150",),
    "181": ("152",),
    "182": ("153",),
    "200": ("270",),
    "300": ("300",),
    "311": ("311",),
    "312": ("312",),
    "313": ("313",),
    "314": ("314",),
    "315": ("315", "319"),
    "316": ("320",),
    "317": ("317",),
    "318": ("331",),
    "319": ("322",),
    "320": ("353",),
    "400": ("400",),
    "411": ("411",),
    "412": ("412",),
    "413": ("414",),
    "414": ("415",),
    "415": ("417",),
    "416": ("418",),
    "417": ("421",),
    "500": ("440",),
}


def lp(p) -> str:
    s = str(p)
    return s if s.startswith("\\\\?\\") else "\\\\?\\" + s


def ct_block(el) -> dict:
    out = {}
    if el is None:
        return out
    for c in el:
        n = ln(c.tag)
        if n.startswith("ct") and (c.text or "").strip():
            v = num(txt(c))
            if v is not None:
                out[n[2:]] = v
    return out


def first_nn(el):
    if el is None:
        return None
    return first(el, "NamNay")


def parse_bctc(path: Path):
    root = ET.parse(path).getroot()
    rec = doc_xml(path)
    if not rec or rec["kind"] != "bctc":
        return None
    rec["cuoi"] = ct_block(first(root, "SoCuoiNam"))
    rec["dau"] = ct_block(first(root, "SoDauNam"))
    kq = first(root, "PL_KQHDSXKD")
    rec["kq_nn"] = ct_block(first_nn(kq))
    lctt_gt = first(root, "PL_LCTTGT")
    lctt_tt = first(root, "PL_LCTTTT")
    if lctt_gt is not None:
        rec["lctt_method"] = "GT"
        rec["lctt_nn"] = ct_block(first_nn(lctt_gt))
    elif lctt_tt is not None:
        rec["lctt_method"] = "TTT"
        rec["lctt_nn"] = ct_block(first_nn(lctt_tt))
    else:
        rec["lctt_method"] = None
        rec["lctt_nn"] = {}
    rec["path"] = path
    return rec


def map_cdkt(cuoi: dict) -> dict:
    out = {}
    for code, keys in TT200_MAP.items():
        vals = [cuoi.get(k) for k in keys]
        if all(v is None for v in vals):
            out[code] = 0.0
        else:
            out[code] = float(sum(v or 0 for v in vals))
    return out


def snap_style(cell):
    if isinstance(cell, MergedCell) or not cell.has_style:
        return None
    return {
        "font": copy(cell.font),
        "border": copy(cell.border),
        "fill": copy(cell.fill),
        "nf": cell.number_format,
        "align": copy(cell.alignment),
        "protection": copy(cell.protection),
    }


def apply_style(cell, st, value, nf=None):
    cell.value = value
    if st:
        cell.font = st["font"]
        cell.border = st["border"]
        cell.fill = st["fill"]
        cell.number_format = nf or st["nf"]
        cell.alignment = st["align"]
        cell.protection = st["protection"]
    elif nf:
        cell.number_format = nf
        cell.font = FONT


def load_bctc():
    seen, recs = set(), []
    for f in sorted(glob.glob(str(XML_DIR / "BCTC*.xml"))):
        p = Path(f)
        h = hashlib.sha256(p.read_bytes()).hexdigest()
        if h in seen:
            continue
        seen.add(h)
        r = parse_bctc(p)
        if r and (not r["mst"] or r["mst"].startswith(MST)):
            recs.append(r)
    return ban_hieu_luc(recs, lambda r: r["nam"])


def khau_hao_nam(best: dict) -> dict:
    """2020-2022: LCTT GT ct02. 2023-2024: delta HM 223 khi NG 222 không đổi. 2025: None."""
    out = {}
    for y in YEARS:
        r = best[y]
        item = {"value": None, "nguon": "", "ghi_chu": ""}
        if r["lctt_method"] == "GT" and r["lctt_nn"].get("02") is not None:
            item["value"] = float(r["lctt_nn"]["02"])
            item["nguon"] = f"LCTT gián tiếp (PL_LCTTGT) ct02 · {r['file']}"
        else:
            ng_d = r["dau"].get("222")
            ng_c = r["cuoi"].get("222")
            hm_d = r["dau"].get("223")
            hm_c = r["cuoi"].get("223")
            if None not in (ng_d, ng_c, hm_d, hm_c) and ng_d == ng_c:
                delta = hm_d - hm_c  # 223 âm: dau-cuoi > 0 = khấu hao trong kỳ
                if delta > 0:
                    item["value"] = float(delta)
                    item["nguon"] = (
                        f"Biến động HM 223 (NG 222 không đổi {ng_c:,.0f}) · {r['file']}"
                    )
                    item["ghi_chu"] = (
                        "LCTT trực tiếp không có dòng khấu hao; lấy delta HM vì không thanh lý."
                    )
                else:
                    item["nguon"] = "HM 223 không tăng"
                    item["ghi_chu"] = "Không lấy số."
            else:
                item["nguon"] = f"LCTT {r['lctt_method']} không có ct02 khấu hao"
                item["ghi_chu"] = (
                    f"NG 222 đầu {ng_d} cuối {ng_c}; HM 223 đầu {hm_d} cuối {hm_c}. "
                    "Có thanh lý/điều chuyển TSCĐ nên không dùng delta HM."
                )
        out[y] = item
    return out


def dien_cdkt(ws, best, bc: list) -> None:
    f5_truoc = ws["F5"].value
    ws["F5"] = "Từ năm 2020 đến năm 2025"
    ws["F5"].font = FONT_B
    bc.append(f"- F5: `{f5_truoc}` → `Từ năm 2020 đến năm 2025`.")

    # Snapshot J-O rows 11-109
    snap = {}
    style_ref = None
    for r in range(11, 110):
        snap[r] = {}
        for c in range(COL0, COL0 + 6):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell):
                snap[r][c] = {"value": None, "style": None, "merged": True}
            else:
                st = snap_style(cell)
                snap[r][c] = {"value": cell.value, "style": st, "merged": False}
                if st and isinstance(cell.value, (int, float)) and style_ref is None:
                    style_ref = st

    nam_truoc = [snap[11][c]["value"] for c in range(COL0, COL0 + 6)]
    bc.append("Năm trước (J-O): " + " ".join(str(x) for x in nam_truoc))

    # Unmerge M:N (cột 13-14) rồi ghép dọc từng cột như J/K/L/O
    mn = [
        rng
        for rng in list(ws.merged_cells.ranges)
        if rng.min_col == 13 and rng.max_col == 14
    ]
    for rng in mn:
        ws.unmerge_cells(str(rng))
        if rng.max_row > rng.min_row:
            try:
                ws.merge_cells(
                    start_row=rng.min_row,
                    start_column=13,
                    end_row=rng.max_row,
                    end_column=13,
                )
            except ValueError:
                pass
            try:
                ws.merge_cells(
                    start_row=rng.min_row,
                    start_column=14,
                    end_row=rng.max_row,
                    end_column=14,
                )
            except ValueError:
                pass
    bc.append(f"- Đã tách {len(mn)} vùng gộp M:N để cột N nhận năm 2024.")

    # Shift: old J,K,L,M,O (2021-2025) -> K,L,M,N,O ; J = 2020
    # old col: 10,11,12,13,15  -> new 11,12,13,14,15
    old_to_new = {10: 11, 11: 12, 12: 13, 13: 14, 15: 15}
    hang_ma = {}
    for r in range(12, 110):
        ma = ws.cell(r, 8).value
        if ma is None:
            continue
        ma = str(ma).strip()
        if ma.isdigit():
            hang_ma[ma] = r

    diffs = []
    filled_2020 = []
    for r in range(11, 110):
        ma = ws.cell(r, 8).value
        ma = str(ma).strip() if ma is not None else ""
        # write shifted years first
        payload = {}
        for old, new in old_to_new.items():
            payload[new] = snap[r][old]
        for new, meta in payload.items():
            cell = ws.cell(r, new)
            if isinstance(cell, MergedCell):
                continue
            val = meta["value"]
            st = meta["style"] or style_ref
            if r == 11:
                # years rewritten below
                continue
            apply_style(cell, st, val)

        # year header
        if r == 11:
            for i, y in enumerate(YEARS):
                cell = ws.cell(11, COL0 + i)
                if isinstance(cell, MergedCell):
                    continue
                st = snap[11][COL0]["style"] or FONT_B
                apply_style(cell, snap[11][COL0]["style"], y)
                cell.font = FONT_B
                cell.alignment = Alignment(horizontal="center", vertical="center")
            continue

        # 2020 into J
        cell_j = ws.cell(r, COL0)
        if isinstance(cell_j, MergedCell):
            continue
        if ma in TT200_MAP:
            v2020 = map_cdkt(best[2020]["cuoi"]).get(ma)
            st = snap[r][11]["style"] or snap[r][10]["style"] or style_ref
            apply_style(cell_j, st, v2020, nf=NF)
            filled_2020.append((ma, r, v2020))
        elif snap[r][COL0]["value"] not in (None, "") and r > 11:
            # không có mã: xóa số năm 2021 đang nằm J (đã chuyển sang K)
            if isinstance(snap[r][COL0]["value"], (int, float)):
                apply_style(cell_j, snap[r][COL0]["style"], None)

    nam_sau = [ws.cell(11, c).value for c in range(COL0, COL0 + 6)]
    bc.append("Năm sau (J-O): " + " ".join(str(x) for x in nam_sau))

    # Đối chiếu 2020-2025 với BCTC
    bc += ["", "### Đối chiếu CDKT với BCTC SoCuoiNam", ""]
    for y in YEARS:
        mapped = map_cdkt(best[y]["cuoi"])
        col = COL0 + (y - 2020)
        lech = []
        khop = 0
        for ma, r in hang_ma.items():
            if ma not in mapped:
                continue
            cell = ws.cell(r, col)
            cur = None if isinstance(cell, MergedCell) else cell.value
            exp = mapped[ma]
            if cur is None and exp == 0:
                khop += 1
                continue
            try:
                same = abs(float(cur or 0) - float(exp)) < 0.5
            except (TypeError, ValueError):
                same = False
            if same:
                khop += 1
            else:
                lech.append(f"{ma}: sheet={cur} BCTC={exp:,.0f}")
        file = best[y]["file"]
        if lech:
            diffs.append(y)
            bc.append(
                f"- **{y}** `{file}`: lệch {len(lech)} chỉ tiêu. " + "; ".join(lech[:8])
            )
        else:
            bc.append(f"- {y} `{file}`: khớp {khop} chỉ tiêu map TT200→CDKT.")

    # Một số chỉ tiêu trọng yếu 2020
    m2020 = map_cdkt(best[2020]["cuoi"])
    bc += [
        "",
        "### Số 2020 vừa điền (SoCuoiNam)",
        "",
        f"- 110 Tiền: {m2020['110']:,.0f}",
        f"- 130 Phải thu: {m2020['130']:,.0f}",
        f"- 140 HTK: {m2020['140']:,.0f}",
        f"- 150 TSCĐ: {m2020['150']:,.0f} (TT200 220)",
        f"- 200 Tổng TS: {m2020['200']:,.0f}",
        f"- 300 Nợ: {m2020['300']:,.0f} (vay 316 = TT200 320 = {m2020['316']:,.0f})",
        f"- 400 VCSH: {m2020['400']:,.0f}",
        f"- 417 LNST: {m2020['417']:,.0f}",
        f"- 500 Tổng NV: {m2020['500']:,.0f}",
    ]
    if diffs:
        bc.append("Có năm lệch so với BCTC: " + ", ".join(str(x) for x in diffs))
    else:
        bc.append("Không có lệch CDKT 2020-2025 so với BCTC SoCuoiNam (map hiện hành).")

    # width N
    if ws.column_dimensions["M"].width:
        ws.column_dimensions["N"].width = ws.column_dimensions["M"].width


def dien_ebitda(ws, best, khau: dict, bc: list) -> None:
    # C-H = 2020-2025, I = Tổng
    kq_col = {2020: "N", 2021: "O", 2022: "P", 2023: "Q", 2024: "R", 2025: "S"}
    year_excel = {2020: "C", 2021: "D", 2022: "E", 2023: "F", 2024: "G", 2025: "H"}

    # Title block
    ws["A1"] = "PHÂN TÍCH EBITDA (NĐ 20/2017, NĐ 68/2020, NĐ 132/2020)"
    ws["A1"].font = FONT_B
    ws["A2"] = "Công ty TNHH Thanh Thanh Phương - MST 3600840461 - kỳ 2020-2025"
    ws["A2"].font = FONT
    ws["A3"] = (
        "LN HĐKD = KQKDSXKD mã 30; lãi vay = mã 23; lãi tiền gửi = mã 21. "
        "Khấu hao: LCTT GT ct02 (2020-2022); delta HM 223 khi NG 222 không đổi (2023-2024). "
        "Năm 2025 để trống vì thanh lý TSCĐ, LCTT trực tiếp không có dòng khấu hao."
    )
    ws["A3"].font = FONT_NOTE
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[3].height = 36
    ws.merge_cells("A3:I3")

    headers = ["Số TT", "Chỉ tiêu"] + [f"Năm {y}" for y in YEARS] + ["Tổng"]
    for i, h in enumerate(headers, 1):
        cell = ws.cell(6, i, h)
        cell.font = FONT_B
        cell.alignment = Alignment(horizontal="center")

    # Clear old leftover E16=0 and old H totals that will move to I
    for r in range(9, 18):
        for c in range(3, 11):
            cell = ws.cell(r, c)
            if r == 6:
                continue
            # keep B labels and A STT
            if c >= 3:
                pass

    labels = {
        9: (1, "Lợi nhuận thuần từ hoạt động kinh doanh"),
        10: (2, "Khấu hao"),
        11: (3, "Tổng chi phí lãi vay"),
        12: (4, "Lãi tiền gửi"),
        13: (5, "Tổng LN thuần cộng khấu hao và cộng lãi vay (EBITDA)"),
        14: (6, "Trần 30% EBITDA theo Nghị định 20, 68 và 132"),
        15: (7, "Chi phí lãi vay không hợp lệ"),
        16: (8, "Công ty đã loại trừ"),
        17: (9, "Chênh lệch"),
    }
    for r, (stt, ten) in labels.items():
        ws.cell(r, 1).value = stt
        ws.cell(r, 1).font = FONT_B
        ws.cell(r, 2).value = ten
        ws.cell(r, 2).font = FONT

    for y, col in year_excel.items():
        kcol = kq_col[y]
        # 30, 23, 21
        ws[f"{col}9"] = f"=KQKDSXKD!{kcol}22"
        kh = khau[y]["value"]
        ws[f"{col}10"] = kh  # None nếu không có nguồn
        if kh is None:
            ws[f"{col}10"].comment = Comment(
                khau[y]["ghi_chu"] or khau[y]["nguon"], "Javis"
            )
        else:
            ws[f"{col}10"].comment = Comment(khau[y]["nguon"], "Javis")
        ws[f"{col}11"] = f"=KQKDSXKD!{kcol}19"
        ws[f"{col}12"] = f"=KQKDSXKD!{kcol}17"
        ws[f"{col}13"] = f"={col}9+{col}10+{col}11-{col}12"
        ws[f"{col}14"] = f"={col}13*0.3"
        ws[f"{col}15"] = f"=IF({col}14<0,{col}11,MAX({col}11-{col}14,0))"
        ws[f"{col}16"] = None  # không bịa số công ty đã loại trừ
        ws[f"{col}17"] = f"={col}16-{col}15"
        for r in range(9, 18):
            cell = ws[f"{col}{r}"]
            cell.font = FONT
            cell.number_format = NF

    # Tổng cột I
    ws["I6"] = "Tổng"
    ws["I6"].font = FONT_B
    for r in range(9, 18):
        ws.cell(r, 9).value = f"=SUM(C{r}:H{r})"
        ws.cell(r, 9).font = FONT
        ws.cell(r, 9).number_format = NF

    # Ghi chú nguồn khấu hao
    ws["A19"] = "Nguồn khấu hao"
    ws["A19"].font = FONT_B
    row = 20
    for y in YEARS:
        ws.cell(row, 1).value = y
        ws.cell(row, 1).font = FONT
        txtv = khau[y]["nguon"]
        if khau[y]["value"] is not None:
            txtv = f"{khau[y]['value']:,.0f} · " + txtv
        else:
            txtv = "(trống) · " + txtv
        if khau[y]["ghi_chu"]:
            txtv += " · " + khau[y]["ghi_chu"]
        ws.cell(row, 2).value = txtv
        ws.cell(row, 2).font = FONT_NOTE
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        ws.cell(row, 2).alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row, 2).fill = FILL_NOTE
        row += 1

    ws.cell(row, 1).value = "Lưu ý"
    ws.cell(row, 1).font = FONT_B
    ws.cell(row, 2).value = (
        "Wiki kỹ thuật EBITDA có chỗ ghi KQKD mã 50; sheet Bang tinh và NĐ 132 dùng "
        "lợi nhuận thuần từ hoạt động kinh doanh = B02 mã 30 (hàng 9). "
        "Cột Tổng cộng luôn các năm 2020-2025. Mở Excel để máy tính công thức."
    )
    ws.cell(row, 2).font = FONT_NOTE
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
    ws.cell(row, 2).alignment = Alignment(wrap_text=True)
    ws.row_dimensions[row].height = 36

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 62
    for col in "CDEFGHI":
        ws.column_dimensions[col].width = 16

    bc += ["", "### EBITDA 2020-2025", ""]
    for y in YEARS:
        k = khau[y]
        so = f"{k['value']:,.0f}" if k["value"] is not None else "trống"
        bc.append(f"- {y}: khấu hao = {so} ({k['nguon']})")
        if k["ghi_chu"]:
            bc.append(f"  {k['ghi_chu']}")
    bc.append(
        "- LN HĐKD / lãi vay / lãi TG: công thức `KQKDSXKD!N-S` hàng 22 / 19 / 17 "
        "(mã 30 / 23 / 21). Cần Excel tính lại."
    )
    bc.append("- Hàng 8 'Công ty đã loại trừ': để trống, không ghi 0 giả.")


def main():
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BANG.with_name(f"Bang tinh_backup_before_cdkt_ebitda_{stamp}.xlsx")
    shutil.copy2(BANG, backup)

    best = load_bctc()
    missing = [y for y in YEARS if y not in best]
    if missing:
        raise SystemExit(f"Thiếu BCTC hiệu lực năm {missing}")

    khau = khau_hao_nam(best)
    wb = load_workbook(lp(BANG))
    bc = [
        "# Báo cáo điền CDKT và lập EBITDA 2020-2025 - Thanh Thanh Phương 3600840461",
        "",
        f"Ngày chạy: {datetime.now():%d/%m/%Y %H:%M} (Asia/Ho_Chi_Minh).",
        f"Sao lưu: `{backup.name}`.",
        "Nguồn: XML BCTC SoCuoiNam / KQKD NamNay / LCTT. Không viết từ PHOI.",
        "Không sửa KQKDSXKD 2015-2019, không sửa DTCHEP, không viết sheet `CĐKT `.",
        "",
        "## BCTC hiệu lực",
        "",
    ]
    for y in YEARS:
        r = best[y]
        bc.append(
            f"- {y}: `{r['file']}` loai={r['loai']} lan={r['so_lan']} "
            f"LCTT={r['lctt_method']}"
        )

    bc += ["", "## CDKT", ""]
    dien_cdkt(wb["CDKT"], best, bc)
    dien_ebitda(wb["EBITDA"], best, khau, bc)

    # Sheet CĐKT : chỉ ghi nhận, không sửa
    other = [n for n in wb.sheetnames if "CĐKT" in n]
    bc += [
        "",
        "## Sheet `CĐKT ` (không sửa lượt này)",
        "",
        f"- Tên sheet: {other!r}. Năm header hiện 2018 / 2020-2024, cột 2020 trống, thiếu 2025.",
        "- Identity H5-H8 = `KQKDSXKD!F5..F8`. Muốn điền sheet này thì dặn thêm.",
        "",
        "## Việc chưa làm",
        "",
        "- DTCHEP vẫn chữ cột cũ sau dồn KQKDSXKD (không đụng lượt này).",
        "- Excel chưa tính công thức EBITDA / KQKD / So sánh DThu.",
        "- Khấu hao 2025 để trống (thiếu nguồn).",
    ]

    wb.save(lp(BANG))
    SAO.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, SAO)
    VAULT.mkdir(parents=True, exist_ok=True)
    shutil.copy2(BANG, VAULT / "Bang tinh.xlsx")
    bao = VAULT / "Bang_tinh_CDKT_EBITDA_2020-2025_bao_cao.md"
    bao.write_text("\n".join(bc) + "\n", encoding="utf-8")

    # Xác nhận file đã ghi
    chk = load_workbook(lp(BANG), data_only=False)
    cd = chk["CDKT"]
    eb = chk["EBITDA"]
    print("\n".join(bc))
    print("BACKUP", backup)
    print("CDKT F5", cd["F5"].value)
    print("CDKT years", [cd.cell(11, c).value for c in range(10, 16)])
    print("CDKT J14 110 2020", cd.cell(14, 10).value)
    print("CDKT O14 110 2025", cd.cell(15, 15).value)
    print("EBITDA C6:I6", [eb.cell(6, c).value for c in range(3, 10)])
    print("EBITDA C9", eb["C9"].value, "C10", eb["C10"].value, "H10", eb["H10"].value)
    print("SAVED", BANG)
    print("VAULT", VAULT / "Bang tinh.xlsx")
    print("BAO", bao)


if __name__ == "__main__":
    main()
