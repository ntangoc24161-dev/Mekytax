"""Lệnh 2: dựng KQ2.1 v2 cho THANH_SEN, kỳ 2024-2025. Sao mẫu rồi điền; thiếu nguồn để trống / Chưa đủ nguồn."""
import re
import shutil
from collections import defaultdict
from copy import copy
from xml.etree import ElementTree as ET
import openpyxl
from openpyxl.styles import Font, PatternFill
import build_books as m
import build_kq22 as k

OUT = k.OUT
TPL = m.b.MAU / "KQ2.1_Phan_tich_CQT.xlsx"
DST = OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
YEARS = (2024, 2025)
NA = "Chưa đủ nguồn"


def f(v):
    return float(v or 0)


def effective_returns():
    out = {}
    for x in k.load(k.K11, "IN03_ToKhai_GTGT"):
        if str(x["Nam"]) in ("2024", "2025") and x["La_ban_hieu_luc"] == "Có":
            q = int(str(x["Ky"]).split("/")[0])
            key = (int(x["Nam"]), q)
            vals = tuple(f(x[f"ct{i}"]) for i in (22, 23, 24, 25, 26, 29, 30, 32, 33, 34, 35, 37, 38, 39, 40, 42, 43))
            if key in out and out[key][1] != vals:
                raise SystemExit(f"Hai tờ khai hiệu lực khác số cho {key}")
            out[key] = (x, vals)
    assert len(out) == 8, sorted(out)
    return {key: v[0] for key, v in out.items()}


def invoices(sheet_path, sheet, chieu):
    rows = []
    for x in k.load(sheet_path, sheet):
        if x["Chieu"] == chieu and str(x["Tinh_vao_tong"]).startswith("Có") and str(x["Nam"]) in ("2024", "2025"):
            rows.append(x)
    return rows


def tndn_revenue():
    """Doanh thu bán hàng (PL 03-1A, ct04) của tờ khai TNDN nộp sau cùng, thư mục dữ liệu cơ quan thuế."""
    best = {}
    for path in m.b.RAW.rglob("*.xml"):
        if "TNDN" not in path.name.upper() or not path.relative_to(m.b.RAW).parts[0].startswith("1."):
            continue
        root = ET.parse(path).getroot()
        tag = lambda e: e.tag.split("}")[-1]
        info = {tag(e): (e.text or "").strip() for e in root.iter() if tag(e) in ("kyKKhai", "soLan")}
        pl = next((e for e in root.iter() if tag(e) == "PLuc_03_1A_TNDN"), None)
        ct04 = next((x.text for x in pl.iter() if tag(x) == "ct04"), None) if pl is not None else None
        if ct04 and info.get("kyKKhai", "").isdigit():
            y, lan = int(info["kyKKhai"]), int(info.get("soLan") or 0)
            if y not in best or lan > best[y][0]:
                best[y] = (lan, float(ct04))
    return {y: v[1] for y, v in best.items()}


def sheet_gtgt(ws, bc, so_cai):
    tk = effective_returns()
    for y, first in ((2024, 122), (2025, 136)):
        for q in range(1, 5):
            r, x = first + q - 1, tk[(y, q)]
            for col, tag in zip("BCDEIKLMNOP", ("ct26", "ct29", "ct30", "ct32", "ct33", "ct23", "ct25", "ct37", "ct38", "ct39", "ct42")):
                k.put(ws, f"{col}{r}", f(x[tag]))
    k.put(ws, "R121", f(tk[(2024, 1)]["ct22"]))
    for a, z in ((9, 120), (126, 133), (140, 147)):
        for r in range(a, z + 1):
            ws.row_dimensions[r].hidden = True

    ban01 = invoices(k.K11, "IN01_HDDT", "BAN")
    ban02 = invoices(k.K12, "IN02_BangKe", "BAN")
    # PHẦN II: mỗi tờ khai quý một dòng; mỗi năm một dòng cộng, chỉ dòng năm mới có TNDN và BCTC
    ws["A154"].value = "Kỳ"
    ws["A155"].value = "Quý / Năm"
    tndn = tndn_revenue()
    for y, first in ((2024, 156), (2025, 161)):
        for q in range(1, 5):
            r = first + q - 1
            ws[f"A{r}"].value = f"Q{q}/{y}"
            a = [x for x in ban01 if int(x["Nam"]) == y and int(x["Quy"]) == q]
            b = [x for x in ban02 if int(x["Nam"]) == y and int(x["Quy"]) == q]
            for col, v in (("B", sum(f(x["GT_chua_thue"]) for x in a)), ("C", sum(f(x["Thue_GTGT"]) for x in a)),
                           ("D", sum(f(x["GT_chua_thue"]) for x in b)), ("E", sum(f(x["Thue_GTGT"]) for x in b)),
                           ("F", f(tk[(y, q)]["ct34"])), ("G", f(tk[(y, q)]["ct35"]))):
                k.put(ws, f"{col}{r}", round(v))
            ws[f"H{r}"].value = ws[f"I{r}"].value = None
        t = first + 4
        ws[f"A{t}"].value = f"Năm {y}"
        for col in "BCDEFG":
            k.put(ws, f"{col}{t}", f"=SUM({col}{first}:{col}{t - 1})", k.MONEY)
        k.put(ws, f"H{t}", tndn[y])
        k.put(ws, f"I{t}", round(bc[(y, "KQKD", "01")]))
        ws[f"J{t}"] = (f'=IF(COUNT(B{t},D{t},F{t},H{t},I{t})<5,"Chưa đủ nguồn",'
                       f'IF(AND(B{t}=D{t},D{t}=F{t},F{t}=H{t},H{t}=I{t}),"Khớp","Lệch"))')
        for col in "ABCDEFGHIJ":
            c = ws[f"{col}{t}"]
            ft = copy(c.font)
            c.font = Font(name="Times New Roman", size=11, bold=True, color=ft.color)
            c.fill = PatternFill("solid", fgColor="D9E1F2")

    mua01 = invoices(k.K11, "IN01_HDDT", "MUA")
    mua02 = invoices(k.K12, "IN02_BangKe", "MUA")
    for y, r in ((2024, 156), (2025, 161)):  # cùng dòng kỳ với Phần II
        for q in range(1, 5):
            a = [x for x in mua01 if int(x["Nam"]) == y and int(x["Quy"]) == q]
            b = [x for x in mua02 if int(x["Nam"]) == y and int(x["Quy"]) == q]
            no133 = sum(t["no"] for t in so_cai[y]["133"]["txn"] if (t["gs"].month - 1) // 3 + 1 == q)
            k.put(ws, f"L{r}", f"Q{q}/{y}")
            for col, v in (("M", sum(f(x["GT_chua_thue"]) for x in a)), ("N", sum(f(x["GT_chua_thue"]) for x in b)),
                           ("O", f(tk[(y, q)]["ct23"])), ("S", sum(f(x["Thue_GTGT"]) for x in a)),
                           ("T", sum(f(x["Thue_GTGT"]) for x in b)), ("U", f(tk[(y, q)]["ct24"])), ("Y", no133)):
                k.put(ws, f"{col}{r}", round(v))
            r += 1
    return tk


def sheet_ncc(ws):
    def key(x, so, mst):
        return (re.sub(r"\D", "", str(x[so])).lstrip("0"), re.sub(r"\D", "", str(x[mst])))

    a = invoices(k.K11, "IN01_HDDT", "MUA")
    b = invoices(k.K12, "IN02_BangKe", "MUA")
    bk = defaultdict(list)
    for x in b:
        bk[key(x, "So_HD", "MST_chuan")].append(x)
    rows, used = [], set()
    for x in a:
        kk = key(x, "So_HD", "MST_DoiTac_chuan")
        src = "Chung" if kk in bk else "Chỉ HĐĐT"
        used.add(kk)
        rows.append([str(x["MST_DoiTac_chuan"]), x["Ten_NB"], str(x["So_HD"]), x["Ngay_HD"], x["Mat_hang"],
                     f(x["GT_chua_thue"]), f(x["Thue_GTGT"]), src])
    for kk, lst in bk.items():
        if kk not in used:
            for x in lst:
                rows.append([str(x["MST_chuan"]), x["Ten_DoiTac"], str(x["So_HD"] or ""), x["Ngay_HD"], x["Mat_hang"],
                             f(x["GT_chua_thue"]), f(x["Thue_GTGT"]), "Chỉ bảng kê"])
    rows.sort(key=lambda r: (r[0], str(r[3]), r[2]))
    base = [copy(ws.cell(8, c)._style) for c in range(1, 13)]
    last = 7 + len(rows)
    for i, row in enumerate(rows):
        r = 8 + i
        for c in range(1, 13):
            ws.cell(r, c)._style = copy(base[c - 1])
        for col, v, fmt in zip("ABCDEFGHI", [i + 1] + row,
                               ("0", "@", None, "@", "dd/mm/yyyy", None, k.MONEY, k.MONEY, None)):
            c = ws[f"{col}{r}"]
            c.value = v
            if fmt:
                c.number_format = fmt
        ws[f"J{r}"] = ws[f"K{r}"] = ws[f"L{r}"] = None
        ws[f"J{r}"].value = ws[f"K{r}"].value = ws[f"L{r}"].value = NA
    total = defaultdict(float)
    for row in rows:
        total[row[0]] += row[5]
    top = sorted(total.items(), key=lambda kv: -kv[1])[:5]
    ratio = sum(v for _, v in top) / sum(total.values())
    names = {row[0]: row[1] for row in rows}
    ws["E5"].value = None
    ws["F5"].value = NA
    ws["I5"].value = ratio
    ws["I5"].number_format = "0.00%"
    ws["H5"] = '=IF(I5="","Chưa đủ nguồn",IF(I5>$D$4,"Vượt ngưỡng","Không vượt"))'
    ws["G5"].value = "Tỷ trọng Top-5 NCC (cờ ở H5, tỷ lệ ở I5):"
    return rows, last, ratio, [(mst, names[mst], v) for mst, v in top]


def main():
    bc = k.bctc()
    so_cai = {y: m.parse_so_cai(m.find_file(m.F21, y, "s03b"), y) for y in YEARS}
    shutil.copy2(TPL, DST)
    wb = openpyxl.load_workbook(DST)
    sheet_gtgt(wb["KQ2_Doi_chieu_GTGT"], bc, so_cai)
    rows, last, ratio, top = sheet_ncc(wb["KQ2_NCC_mua_vao"])

    w7 = wb["IN07_NCC_CanhBao"]
    for c in range(1, w7.max_column + 1):
        w7.cell(3, c).value = None
    w7["Q3"].value = "Chưa có sổ CVCBRR, F0, F1 và công văn Công an; chưa tra ĐKKD. Cột J, K, L của KQ2_NCC_mua_vao ghi 'Chưa đủ nguồn'."

    wt = wb["KQ2_TNCN_LD2"]
    for i, y in enumerate(YEARS):
        k.put(wt, f"A{8 + i}", y, "0")
        k.put(wt, f"I{81 + i}", bc[(y, "KQKD", "10")])
    wt["A21"].value = ("Chưa đủ nguồn: IN05 mới ghi nhận tờ khai QTT TNCN, chưa bóc số liệu; chưa có phụ lục 05-1/05-2, "
                       "tờ khai quý và chi phí lương trên BCTC. Các ô để trống, không điền 0.")

    th = wb["KQ2_Tong_hop_co"]
    swaps = [("KQ2_NCC_mua_vao!$L$8:$L$207", f"KQ2_NCC_mua_vao!$K$8:$K${last}"),
             ("KQ2_NCC_mua_vao!$J$8:$J$207", f"KQ2_NCC_mua_vao!$I$8:$I${last}"),
             ("KQ2_NCC_mua_vao!$D$5", "KQ2_NCC_mua_vao!$F$5")]
    changed = 0
    for row in th.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                s = c.value
                for a, z in swaps:
                    s = s.replace(a, z)
                changed += s != c.value
                c.value = s
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=6):
            for c in row:
                if isinstance(c.value, str):
                    c.value = (c.value.replace("[Đủ | Một phần | Chưa có]", "Một phần")
                               .replace("Phiên bản KQ: v1", "Phiên bản KQ: v2"))
    left = k.placeholders(wb)
    wb.save(DST)
    print("ghi:", DST.name, "| công thức đổi vùng:", changed, "| placeholder sót:", left[:5])
    cnt = defaultdict(int)
    for r in rows:
        cnt[r[7]] += 1
    print("NCC dòng:", len(rows), dict(cnt), "| Top-5:", f"{ratio:.1%}")
    for t in top:
        print("   ", t[0], str(t[1])[:45], f"{t[2]:,.0f}")


if __name__ == "__main__":
    main()