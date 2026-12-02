"""Thiết kế lại KQ2_NCC_mua_vao và IN07_NCC_CanhBao: đối chiếu NNT và danh sách mua vào với F0, F1, công an."""
import re
import shutil
from collections import defaultdict
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import build_kq22 as k
import build_kq21 as g
import match_risk as mr

SCR = Path(__file__).parent
DST = Path(__import__("os").environ.get("KQ_DIR") or k.OUT) / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
NNT = mr.NNT
TEN = k.m.b.TEN
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NAVY, SEC = "1F4E78", "D9E1F2"
RED = ("FCE4D6", "C00000")
ORANGE = ("FFF2CC", "B25900")
GREEN = ("E2EFDA", "385723")


def txt(v):
    s = "" if v in (None, "None") else str(v).strip()
    return re.sub(r"\s+", " ", s)


def match(want):
    """Mọi bản ghi trùng MST trong ba nguồn, ghi rõ sheet và cột trúng."""
    rec = defaultdict(list)
    wb = openpyxl.load_workbook(mr.F_CV, read_only=True, data_only=True)
    for sheet, col, role in (("F0", 1, "F0"), ("F1", 1, "F0 (cột bên bán sheet F1)"), ("F1", 8, "F1 (bên mua)")):
        for r in wb[sheet].iter_rows(min_row=8, values_only=True):
            for m in mr.msts(r[col]) if col < len(r) else []:
                if m in want:
                    other = r[8] if col == 1 and sheet == "F1" else (r[1] if sheet == "F1" else None)
                    rec[m].append(dict(role=role, src=f"Sổ CVCBRR, sheet {sheet}", cv=txt(r[3]), ngay=mr.day(r[4]) if r[4] else "",
                                       cq=txt(r[5]), nd=txt(r[6]), other=txt(other)))
    wa = openpyxl.load_workbook(mr.F_CA, read_only=True, data_only=True)
    for sheet, cols in (("NHAP_HO_SO", (9,)), ("XL KET LUAN", (9, 11))):
        for r in wa[sheet].iter_rows(min_row=5, values_only=True):
            for c in cols:
                for m in mr.msts(r[c]) if c < len(r) else []:
                    if m in want:
                        rec[m].append(dict(role="Công an", src=f"Sổ công an, sheet {sheet}" + (" (cột MST bán HĐ)" if c == 11 else ""),
                                           cv=txt(r[2]), ngay=mr.day(r[3]) if r[3] else "", cq=txt(r[4]), nd=txt(r[7]), other=""))
    for m, lst in rec.items():
        seen, out = set(), []
        for x in lst:
            key = (x["role"], x["src"], x["cv"], x["ngay"], x["other"])
            if key not in seen:
                seen.add(key)
                out.append(x)
        rec[m] = out
    return rec


def suppliers():
    def inv_key(x, so, mst):
        return (re.sub(r"\D", "", str(x[so])).lstrip("0"), re.sub(r"\D", "", str(x[mst])))

    a = g.invoices(k.K11, "IN01_HDDT", "MUA")
    b = g.invoices(k.K12, "IN02_BangKe", "MUA")
    in_bk = {inv_key(x, "So_HD", "MST_chuan") for x in b}
    in_hd = {inv_key(x, "So_HD", "MST_DoiTac_chuan") for x in a}
    mh_bk = {inv_key(x, "So_HD", "MST_chuan"): x["Mat_hang"] for x in b}
    lines = []
    for x in a:
        lines.append(dict(mst=(mr.msts(x["MST_DoiTac_chuan"]) or [str(x["MST_DoiTac_chuan"])])[0], ten=x["Ten_NB"], so=str(x["So_HD"]),
                          ky=x["Ky_hieu_HD"], ngay=x["Ngay_HD"], mh=x["Mat_hang"] or mh_bk.get(inv_key(x, "So_HD", "MST_DoiTac_chuan")), gt=float(x["GT_chua_thue"] or 0),
                          thue=float(x["Thue_GTGT"] or 0), nam=int(x["Nam"]),
                          src="Chung" if inv_key(x, "So_HD", "MST_DoiTac_chuan") in in_bk else "Chỉ HĐĐT"))
    for x in b:
        if inv_key(x, "So_HD", "MST_chuan") not in in_hd:
            lines.append(dict(mst=(mr.msts(x["MST_chuan"]) or [str(x["MST_chuan"])])[0], ten=x["Ten_DoiTac"], so=str(x["So_HD"] or ""),
                              ky=None, ngay=x["Ngay_HD"], mh=x["Mat_hang"], gt=float(x["GT_chua_thue"] or 0),
                              thue=float(x["Thue_GTGT"] or 0), nam=int(x["Nam"]), src="Chỉ bảng kê"))
    sup = {}
    for x in lines:
        s = sup.setdefault(x["mst"], dict(mst=x["mst"], ten=x["ten"], n=0, y2024=0.0, y2025=0.0, thue=0.0, one=0, lines=[]))
        s["ten"] = s["ten"] or x["ten"]
        s["n"] += 1
        s[f"y{x['nam']}"] += x["gt"]
        s["thue"] += x["thue"]
        s["one"] += x["src"] != "Chung"
        s["lines"].append(x)
    for s in sup.values():
        s["total"] = s["y2024"] + s["y2025"]
    return sup


def cell(ws, ref_or_rc, value, bold=False, color="000000", fill=None, wrap=False, fmt=None, align=None, size=10, border=True):
    c = ws.cell(*ref_or_rc) if isinstance(ref_or_rc, tuple) else ws[ref_or_rc]
    c.value = value
    c.font = Font(name="Times New Roman", size=size, bold=bold, color=color)
    c.fill = PatternFill("solid", fgColor=fill) if fill else PatternFill()
    c.alignment = Alignment(wrap_text=wrap, vertical="center", horizontal=align)
    c.border = BORDER if border else Border()
    c.number_format = fmt or "General"
    return c


def header(ws, row, names):
    for i, h in enumerate(names, 1):
        cell(ws, (row, i), h, True, "FFFFFF", NAVY, True, align="center")
    ws.row_dimensions[row].height = 30


def section(ws, row, text, ncol):
    for i in range(1, ncol + 1):
        cell(ws, (row, i), text if i == 1 else None, True, NAVY, SEC, border=False)
    ws.row_dimensions[row].height = 18


def clear(ws):
    for mrg in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(mrg))
    ws.delete_rows(1, ws.max_row + 1)
    ws.conditional_formatting = type(ws.conditional_formatting)()
    ws.data_validations.dataValidation = []
    ws.freeze_panes = None
    ws.auto_filter.ref = None
    for d in list(ws.row_dimensions):
        del ws.row_dimensions[d]
    for d in list(ws.column_dimensions):
        del ws.column_dimensions[d]


def main():
    sup = suppliers()
    rec = match(set(sup) | {NNT})
    shutil.copy2(DST, SCR / "KQ2.1_truoc_thiet_ke_NCC.xlsx")
    wb = openpyxl.load_workbook(DST)
    ws, w7 = wb["KQ2_NCC_mua_vao"], wb["IN07_NCC_CanhBao"]
    clear(ws)
    clear(w7)
    dates = f"Sổ CVCBRR sửa {mr.day(__import__('datetime').datetime.fromtimestamp(Path(mr.F_CV).stat().st_mtime))}; " \
            f"sổ công an sửa {mr.day(__import__('datetime').datetime.fromtimestamp(Path(mr.F_CA).stat().st_mtime))}"

    flags = {}
    for m in sup:
        roles = {x["role"] for x in rec.get(m, [])}
        f0 = any(r.startswith("F0") for r in roles)
        flags[m] = dict(f0=f0, ca="Công an" in roles, f1="F1 (bên mua)" in roles,
                        result="F0" if f0 else "Công an" if "Công an" in roles else "Không")
    order = sorted(sup.values(), key=lambda s: ({"F0": 0, "Công an": 1, "Không": 2}[flags[s["mst"]]["result"]],
                                                not flags[s["mst"]]["f1"], -s["total"]))
    total = sum(s["total"] for s in sup.values())

    cell(ws, "A1", "ĐỐI CHIẾU NGƯỜI NỘP THUẾ VÀ NHÀ CUNG CẤP VỚI DANH SÁCH F0, F1, CÔNG AN", True, NAVY, size=14, border=False)
    cell(ws, "A2", f"{TEN} - MST {NNT} | Kỳ 2024-2025 | {dates}", border=False)
    cell(ws, "A3", "Nguyên tắc: (I) so công ty đang xét với F0, F1, công an; (III) so từng nhà cung cấp mua vào với F0 và danh sách công an. "
                   "Cột F1 chỉ để tham khảo. Khớp theo MST. Kết quả là cờ tra cứu, chưa phải kết luận.", border=False)

    section(ws, 5, "I. ĐỐI CHIẾU CÔNG TY ĐANG XÉT", 15)
    header(ws, 6, ["STT", "Danh sách đối chiếu", "Kết quả", "Số công văn", "Ngày", "Cơ quan / Nội dung"])
    checks = [("F0 (sổ CVCBRR, sheet F0)", "F0"), ("F0 theo cột bên bán của sheet F1", "F0 (cột bên bán sheet F1)"),
              ("F1 (sheet F1, cột bên mua)", "F1 (bên mua)"), ("Danh sách công an", "Công an")]
    for i, (name, role) in enumerate(checks):
        r = 7 + i
        hit = [x for x in rec.get(NNT, []) if x["role"] == role]
        vals = [i + 1, name, "CÓ TÊN" if hit else "Không có tên", "; ".join(x["cv"] for x in hit) or None,
                "; ".join(x["ngay"] for x in hit) or None, "; ".join(f"{x['cq']} {x['nd']}" for x in hit) or None]
        color = RED if hit else GREEN
        for c, v in enumerate(vals, 1):
            cell(ws, (r, c), v, c == 3, color[1] if c == 3 else "000000", color[0] if c == 3 else None, wrap=c in (4, 6))

    first = 22
    last = first + len(order) - 1
    rng = lambda c: f"${c}${first}:${c}${last}"
    section(ws, 12, "II. TỔNG HỢP", 15)
    header(ws, 13, ["STT", "Chỉ tiêu", "Số NCC", "Giá trị mua chưa thuế", "Tỷ trọng", "Cờ / Ngưỡng"])
    summary = [
        ("Tổng nhà cung cấp mua vào", f"=COUNTA({rng('B')})", f"=SUM({rng('G')})", None, None),
        ("Thuộc F0 (sổ CVCBRR)", f'=COUNTIF({rng("M")},"F0")', f'=SUMIF({rng("M")},"F0",{rng("G")})', "=D15/$D$14", None),
        ("Có trong danh sách công an (không thuộc F0)", f'=COUNTIF({rng("M")},"Công an")', f'=SUMIF({rng("M")},"Công an",{rng("G")})', "=D16/$D$14", None),
        ("F0 và công an cộng lại (HD03, ngưỡng P13)", "=C15+C16", "=D15+D16", "=D17/$D$14", '=IF(E17>$H$17,"Vượt ngưỡng","Không vượt")'),
        ("5 nhà cung cấp lớn nhất (HD04, ngưỡng P14)", 5, f"=LARGE({rng('G')},1)+LARGE({rng('G')},2)+LARGE({rng('G')},3)+LARGE({rng('G')},4)+LARGE({rng('G')},5)",
         "=D18/$D$14", '=IF(E18>$H$18,"Vượt ngưỡng","Không vượt")'),
        ("Tham khảo: nhà cung cấp là F1 (bên mua trong sổ F1)", f'=COUNTIF({rng("L")},"Có")', f'=SUMIF({rng("L")},"Có",{rng("G")})', "=D19/$D$14", None),
    ]
    for i, (name, c_, d_, e_, f_) in enumerate(summary):
        r = 14 + i
        for col, v, fmt in zip("ABCDEF", (i + 1, name, c_, d_, e_, f_), (None, None, "#,##0", "#,##0", "0.00%", None)):
            cell(ws, f"{col}{r}", v, col == "F", fmt=fmt)
    cell(ws, "G17", "Ngưỡng P13", border=False)
    cell(ws, "H17", 0.05, fmt="0%")
    cell(ws, "G18", "Ngưỡng P14", border=False)
    cell(ws, "H18", 0.5, fmt="0%")

    section(ws, 20, "III. DANH SÁCH NHÀ CUNG CẤP MUA VÀO SO VỚI F0 VÀ CÔNG AN (mỗi nhà cung cấp một dòng; trúng danh sách xếp đầu)", 15)
    header(ws, 21, ["STT", "MST người bán", "Tên người bán", "Số HĐ", "Mua 2024", "Mua 2025", "Tổng chưa thuế", "Thuế GTGT", "Tỷ trọng",
                    "Thuộc F0?", "Danh sách công an?", "F1? (tham khảo)", "Kết quả đối chiếu", "Số công văn", "Số HĐ chỉ ở một nguồn"])
    for i, s in enumerate(order):
        r = first + i
        fl = flags[s["mst"]]
        cvs = "; ".join(dict.fromkeys(x["cv"] for x in rec.get(s["mst"], []) if x["cv"]))
        vals = [i + 1, s["mst"], s["ten"], s["n"], s["y2024"], s["y2025"], f"=E{r}+F{r}", s["thue"], f"=G{r}/$D$14",
                "Có" if fl["f0"] else "Không", "Có" if fl["ca"] else "Không", "Có" if fl["f1"] else "Không", fl["result"], cvs or None, s["one"]]
        fmts = [None, "@", None, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.00%", None, None, None, None, None, "#,##0"]
        for c, (v, fmt) in enumerate(zip(vals, fmts), 1):
            cell(ws, (r, c), v, fmt=fmt)
        tone = RED if fl["result"] != "Không" else ORANGE if fl["f1"] else None
        if tone:
            for c in (2, 3, 10, 11, 12, 13):
                if tone is RED or c in (2, 3, 12):
                    x = ws.cell(r, c)
                    x.fill = PatternFill("solid", fgColor=tone[0])
                    x.font = Font(name="Times New Roman", size=10, bold=c in (12, 13), color=tone[1])
    for c, w in enumerate((6, 44, 58, 19, 16, 16, 17, 15, 9, 11, 13, 12, 15, 34, 12), 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "D22"
    ws.auto_filter.ref = f"A21:O{last}"
    ws.sheet_view.showGridLines = True

    # ---- IN07 ----
    cell(w7, "A1", "IN07 - BẢN GHI TRÙNG MST TRONG SỔ CẢNH BÁO RỦI RO VÀ SỔ CÔNG AN", True, NAVY, size=14, border=False)
    cell(w7, "A2", f"{TEN} - MST {NNT} | {dates}. Công ty đang xét: {'CÓ bản ghi' if rec.get(NNT) else 'không có bản ghi nào'}.", border=False)
    section(w7, 4, "A. NHÀ CUNG CẤP TRÚNG F0 HOẶC DANH SÁCH CÔNG AN (và bản ghi F1 để tham khảo)", 11)
    header(w7, 5, ["STT", "MST", "Tên nhà cung cấp", "Thuộc nhóm", "Nguồn (sổ, sheet)", "Số công văn", "Ngày", "Cơ quan ban hành", "Nội dung",
                   "MST liên quan", "Cán bộ xác nhận"])
    r = 6
    n = 0
    for s in order:
        for x in sorted(rec.get(s["mst"], []), key=lambda x: x["role"]):
            n += 1
            vals = [n, s["mst"], s["ten"], x["role"], x["src"], x["cv"] or None, x["ngay"] or None, x["cq"] or None, x["nd"][:400] or None,
                    x["other"] or None, None]
            for c, v in enumerate(vals, 1):
                cell(w7, (r, c), v, fmt="@" if c == 2 else None, wrap=c in (3, 5, 6, 8, 9))
            tone = ORANGE if x["role"] == "F1 (bên mua)" else RED
            w7.cell(r, 4).fill = PatternFill("solid", fgColor=tone[0])
            w7.cell(r, 4).font = Font(name="Times New Roman", size=10, bold=True, color=tone[1])
            r += 1
    r += 1
    section(w7, r, "B. HÓA ĐƠN MUA VÀO CỦA NHÀ CUNG CẤP THUỘC F0 HOẶC DANH SÁCH CÔNG AN", 11)
    header(w7, r + 1, ["STT", "MST", "Tên nhà cung cấp", "Thuộc nhóm", "Ký hiệu", "Số HĐ", "Ngày", "Giá trị chưa thuế", "Mặt hàng", "Thuế GTGT", "Nguồn dữ liệu"])
    r += 2
    i = 0
    for s in order:
        if flags[s["mst"]]["result"] == "Không":
            continue
        for x in sorted(s["lines"], key=lambda x: str(x["ngay"])):
            i += 1
            vals = [i, s["mst"], s["ten"], flags[s["mst"]]["result"], x["ky"], x["so"], x["ngay"], x["gt"], x["mh"], x["thue"], x["src"]]
            fmts = [None, "@", None, None, None, "@", "dd/mm/yyyy", "#,##0", None, "#,##0", None]
            for c, (v, fmt) in enumerate(zip(vals, fmts), 1):
                cell(w7, (r, c), v, fmt=fmt, wrap=c in (3, 9))
            r += 1
    for c, w in enumerate((6, 17, 46, 24, 32, 24, 13, 32, 62, 15, 18), 1):
        w7.column_dimensions[get_column_letter(c)].width = w
    w7.freeze_panes = "C6"

    # ---- tổng hợp cờ ----
    th = wb["KQ2_Tong_hop_co"]
    N = "KQ2_NCC_mua_vao!"
    th["C12"] = "NCC mua vào thuộc F0 hoặc danh sách công an"
    th["E12"] = "Kết quả đối chiếu = F0 hoặc Công an"
    th["F12"] = f"=COUNTA({N}{rng('M')})"
    th["G12"] = f'=COUNTIF({N}{rng("M")},"F0")+COUNTIF({N}{rng("M")},"Công an")'
    th["H12"] = 0
    th["C13"] = "NCC có hóa đơn chỉ ở một nguồn (bảng kê hoặc HĐĐT)"
    th["E13"] = "Số HĐ chỉ ở một nguồn > 0"
    th["F13"] = f"=COUNT({N}{rng('O')})"
    th["G13"] = f'=COUNTIF({N}{rng("O")},">0")'
    th["H13"] = 0
    for row in (14, 17):
        th[f"F{row}"] = th[f"G{row}"] = th[f"H{row}"] = 0
        th[f"F{row}"].value = th[f"G{row}"].value = th[f"H{row}"].value = 0
    for row, ref in ((15, "F17"), (16, "F18")):
        th[f"F{row}"] = 1
        th[f"G{row}"] = f'=COUNTIF({N}{ref},"Vượt ngưỡng")'
        th[f"H{row}"] = 0
    wb.save(DST)
    print("NCC:", len(order), "| F0:", sum(v["result"] == "F0" for v in flags.values()), "| cong an:", sum(v["result"] == "Công an" for v in flags.values()),
          "| F1 tham khao:", sum(v["f1"] for v in flags.values()), "| NNT ban ghi:", len(rec.get(NNT, [])), "| ban ghi IN07:", n, "| HD chi tiet:", i)
    for s in order:
        fl = flags[s["mst"]]
        if fl["result"] != "Không":
            print("  ", fl["result"], s["mst"], str(s["ten"])[:45], f"{s['total']:,.0f}")


if __name__ == "__main__":
    main()
