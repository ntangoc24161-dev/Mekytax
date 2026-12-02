# -*- coding: utf-8 -*-
"""Dung lai sheet IN05_NLD_TNCN cua Thanh Sen theo mau 16 cot (Bo_bieu_mau_chuan v2).

Nguon: XML QTT TNCN (phu luc 05-1/BK-QTT va 05-2/BK-QTT).
- 2024: TNCN 11320250303538755 2024 bo sung 1.xml (ban bo sung, dung lai nhu ban truoc)
- 2025: 3603403068000-05_QTT_TNCN_TT80-Y2025-L01.xml.xml (ban bo sung)
Bo cuc: moi nam = 1 dong QTT (tong cong thuc) + dong 05-1 + dong 05-2.
"""
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

XML_DIR = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT"
    r"\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\1. DU LIEU THO NGANH THUE\1.1. To khai XML"
)
TARGET = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT"
    r"\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068\4. KET QUA PHAN TICH"
    r"\KQ1.1_Kiem_ke_CQT_3603403068_2024-2025_v1.xlsx"
)
SOURCES = [
    (2024, "TNCN 11320250303538755 2024 bo sung 1.xml"),
    (2025, "3603403068000-05_QTT_TNCN_TT80-Y2025-L01.xml.xml"),
]
SHEET = "IN05_NLD_TNCN"

HEADERS = [
    "Nam_QT", "Ho_ten", "CCCD", "MST_CN", "Nguon_BK", "Loai_thu_nhap", "Tong_TNCT",
    "Thue_da_KT", "Co_trich_10", "Ty_le_KT_thuc_te", "Co_cam_ket", "De_xuat_KT_cam_ket",
    "Ly_do", "Trung_CCCD", "Ghi_chu", "File_nguon",
]
TITLE = "IN05_NLD_TNCN – Danh sách người lao động theo từng năm (phụ lục 05-1/BK-TNCN và 05-2/BK-TNCN)"

FONT = Font(name="Times New Roman", size=11)
FONT_B = Font(name="Times New Roman", size=11, bold=True)
FILL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_QTT = PatternFill("solid", fgColor="EDEDED")
THIN = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
NUM = "#,##0"
PCT = "0.00%"

# Dong bat thuong can giai trinh (ghi vao Ghi_chu)
CCCD_TRUNG_TEN = {
    "001096008167": "Cùng CCCD với người khác năm 2024/2025 nhưng khác họ tên: cần đối chiếu CCCD gốc",
    "034092020241": "Cùng CCCD với người khác năm 2024/2025 nhưng khác họ tên: cần đối chiếu CCCD gốc",
}


def ln(tag):
    return tag.split("}", 1)[-1] if tag else ""


def txt(el):
    return (el.text or "").strip() if el is not None else ""


def num(s):
    s = (s or "").strip()
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        return None


def read_persons(path):
    """Tra ve dict section -> list[person dict] theo thu tu XML."""
    root = ET.parse(path).getroot()
    out = {"05-1": [], "05-2": []}
    for sec in root.iter():
        name = ln(sec.tag)
        if name not in ("PLuc_05_1_BK_QTT", "PLuc_05_2_BK_QTT"):
            continue
        key = "05-1" if "05_1" in name else "05-2"
        for el in sec.iter():
            if ln(el.tag) != "BKeCTietCNhan":
                continue
            f = {}
            for ch in el:
                f[ln(ch.tag)] = txt(ch)
            ho = f.get("ct07", "")
            if not ho:
                continue  # dong rong trong XML (vd 05-2 nam 2025)
            out[key].append({
                "ho_ten": ho,
                "mst_cn": f.get("ct08", ""),
                "cccd": f.get("ct09", ""),
                "tnct": num(f.get("ct12")),
                "thue_kt": num(f.get("ct19")),
                "file": path.name,
            })
    return out


def build_rows():
    rows = []
    for year, fname in SOURCES:
        data = read_persons(XML_DIR / fname)
        rows.append({"kind": "QTT", "year": year, "file": fname,
                     "n51": len(data["05-1"]), "n52": len(data["05-2"])})
        for p in data["05-1"]:
            rows.append({"kind": "NLD", "year": year, "nguon": "05-1", **p})
        for p in data["05-2"]:
            rows.append({"kind": "NLD", "year": year, "nguon": "05-2", **p})
    return rows


def main():
    rows = build_rows()
    wb = load_workbook(TARGET)
    idx = wb.sheetnames.index(SHEET) if SHEET in wb.sheetnames else None
    if idx is not None:
        del wb[SHEET]
        ws = wb.create_sheet(SHEET, idx)
    else:
        ws = wb.create_sheet(SHEET)

    ws["A1"] = TITLE
    ws["A1"].font = FONT_B
    for c, h in enumerate(HEADERS, 1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = FONT_B
        cell.fill = FILL_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN

    first = 3
    last = first + len(rows) - 1
    r = first
    qtt_row = {}
    for item in rows:
        if item["kind"] == "QTT":
            qtt_row[item["year"]] = r
            note = (f"Dòng QTT năm {item['year']}: tổng các dòng NLD cùng năm (công thức). "
                    f"XML: {item['n51']} dòng 05-1, {item['n52']} dòng 05-2 có người lao động.")
            if item["year"] == 2024:
                note += (" So với bản chính thức 11320250303510223: thêm Đỗ Quý Hải, Đào Văn Duẩn, "
                         "Trịnh Văn Sơn; bớt PHAN THÀNH PHÚ, HUỲNH NGUYỄN THÀNH SỰ. Đang dùng bản bổ sung.")
            if item["year"] == 2025:
                note += (" Bản bổ sung L01 (L00 gốc có 4 dòng 05-1 khác số: TNCT 132.000.000, "
                         "thuế 6.690.600). Đang dùng L01.")
            vals = {
                1: item["year"], 2: f"QTT TNCN năm {item['year']} (tổng dòng NLD)", 3: None,
                4: None, 5: "QTT", 6: "Tổng hợp", 7: None, 8: None,
                9: "", 10: None, 11: "", 12: None, 13: None, 14: None,
                15: note, 16: item["file"],
            }
            for c, v in vals.items():
                cell = ws.cell(row=r, column=c, value=v)
                cell.font = FONT_B
                cell.fill = FILL_QTT
                cell.border = THIN
            r += 1
            continue

        y = item["year"]
        nguon = item["nguon"]
        if nguon == "05-1":
            loai = "Tiền lương, tiền công (HĐLĐ)"
            co_trich = "Không áp dụng (05-1)"
            ghi = ""
        else:
            loai = "Không HĐLĐ (05-2)"
            co_trich = "Chưa rõ"
            ghi = "05-2 trong XML không có số tiền, chưa ánh xạ"
        cccd = item["cccd"]
        if cccd in CCCD_TRUNG_TEN:
            ghi = (ghi + "; " if ghi else "") + CCCD_TRUNG_TEN[cccd]
        if nguon == "05-1" and item["thue_kt"] == 0 and item["tnct"]:
            ghi = (ghi + "; " if ghi else "") + "ct19 = 0 trong XML"
        vals = {
            1: y, 2: item["ho_ten"], 3: cccd, 4: item["mst_cn"], 5: nguon,
            6: loai, 7: item["tnct"], 8: item["thue_kt"], 9: co_trich,
            10: f'=IF(OR(G{r}="",G{r}=0),"",H{r}/G{r})',
            11: "Chưa rõ",
            12: f'=IF(E{r}="","",IF(AND(E{r}="05-2",I{r}="Không"),"Có","Không"))',
            13: None, 14: f'=IF(C{r}="","",IF(COUNTIFS($C${first}:$C${last},C{r},$A${first}:$A${last},A{r})>1,"Có","Không"))',
            15: ghi, 16: item["file"],
        }
        for c, v in vals.items():
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = FONT
            cell.border = THIN
        r += 1

    # QTT rows: cong cac dong NLD cung nam (khong tinh dong QTT)
    for year, qr in qtt_row.items():
        rng = f"$A${first}:$A${last}"
        ws.cell(row=qr, column=7, value=f'=SUMIFS($G${first}:$G${last},{rng},A{qr},$E${first}:$E${last},"<>QTT")').number_format = NUM
        ws.cell(row=qr, column=8, value=f'=SUMIFS($H${first}:$H${last},{rng},A{qr},$E${first}:$E${last},"<>QTT")').number_format = NUM
        ws.cell(row=qr, column=10, value=f'=IF(OR(G{qr}="",G{qr}=0),"",H{qr}/G{qr})').number_format = PCT

    for row in ws.iter_rows(min_row=first, max_row=last, min_col=7, max_col=8):
        for cell in row:
            if cell.number_format == "General":
                cell.number_format = NUM
    for row in ws.iter_rows(min_row=first, max_row=last, min_col=10, max_col=10):
        for cell in row:
            cell.number_format = PCT

    widths = {1: 9, 2: 30, 3: 16, 4: 16, 5: 10, 6: 26, 7: 16, 8: 16, 9: 20, 10: 14,
              11: 13, 12: 16, 13: 12, 14: 14, 15: 70, 16: 44}
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "C3"
    ws.auto_filter.ref = f"A2:P{last}"
    wb.save(TARGET)
    print("rows written:", last - first + 1, "range", first, last)
    for y, qr in qtt_row.items():
        print("QTT", y, "row", qr)


if __name__ == "__main__":
    main()
