"""1) Trạng thái hóa đơn: chỉ loại mã 4, 6 (KQ1.1 IN01, KQ2.1 GTGT).
2) KQ2_NCC_mua_vao và IN07: công ty đang xét so F0, F1, công an; danh sách mua vào CHỈ so sheet F0 của sổ CVCBRR."""
import datetime as dt
import re
import shutil
from collections import defaultdict
from pathlib import Path
import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
import build_kq22 as k
import build_kq21 as g
import match_risk as mr
import redo_ncc as rn

SCR = Path(__file__).parent
K11 = k.K11
K21 = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
NNT = mr.NNT
for p in (K11, K21):
    with open(p, "r+b"):
        pass  # báo lỗi ngay nếu file đang mở
shutil.copy2(K11, SCR / "KQ1.1_truoc_sua_trang_thai.xlsx")
shutil.copy2(K21, SCR / "KQ2.1_truoc_sua_F0_lan2.xlsx")

# ---------- 1. KQ1.1 ----------
REASON = {"4": "Không (mã 4: đã bị thay thế)", "6": "Không (mã 6: đã hủy)"}
wb = openpyxl.load_workbook(K11)
ws = wb["IN01_HDDT"]
head = {c.value: c.column for c in ws[2]}
changed = 0
for r in range(3, ws.max_row + 1):
    tt = str(ws.cell(r, head["Trang_thai_HD"]).value or "")
    if not tt:
        continue
    new = REASON.get(tt, "Có")
    if ws.cell(r, head["Tinh_vao_tong"]).value != new:
        ws.cell(r, head["Tinh_vao_tong"]).value = new
        changed += 1
wb.save(K11)
print("IN01 doi co:", changed, "dong")

# ---------- 2. GTGT ----------
ban = g.invoices(K11, "IN01_HDDT", "BAN")
mua = g.invoices(K11, "IN01_HDDT", "MUA")
wb = openpyxl.load_workbook(K21)
gt = wb["KQ2_Doi_chieu_GTGT"]
assert gt["U155"].value == "GT HĐĐT (CQ thuế)" and gt["AA155"].value == "Thuế HĐĐT" and gt["B155"].value == "DT HĐĐT"
for y, first in ((2024, 156), (2025, 161)):
    for q in range(1, 5):
        r = first + q - 1
        a = [x for x in ban if int(x["Nam"]) == y and int(x["Quy"]) == q]
        m_ = [x for x in mua if int(x["Nam"]) == y and int(x["Quy"]) == q]
        for col, v in (("B", sum(float(x["GT_chua_thue"] or 0) for x in a)), ("C", sum(float(x["Thue_GTGT"] or 0) for x in a)),
                       ("U", sum(float(x["GT_chua_thue"] or 0) for x in m_)), ("AA", sum(float(x["Thue_GTGT"] or 0) for x in m_))):
            gt[f"{col}{r}"].value = round(v)


# ---------- 3. NCC ----------
def dig(v):
    return (mr.msts(v) or [re.sub(r"\D", "", str(v))])[0]


def so_(v):
    return re.sub(r"\D", "", str(v or "")).lstrip("0")


def suppliers():
    """Một dòng hóa đơn một lần: ghép bảng kê với HĐĐT theo số+MST, rồi cùng ngày+tiền (khác cách ghi số hoặc MST)."""
    bk = g.invoices(k.K12, "IN02_BangKe", "MUA")
    used = [False] * len(bk)
    by_key, by_amt = defaultdict(list), defaultdict(list)
    for i, x in enumerate(bk):
        by_key[(so_(x["So_HD"]), dig(x["MST_chuan"]))].append(i)
        by_amt[(str(x["Ngay_HD"])[:10], round(float(x["GT_chua_thue"] or 0)))].append(i)
    lines, pending = [], []
    for x in mua:
        line = dict(mst=dig(x["MST_DoiTac_chuan"]), ten=x["Ten_NB"], so=str(x["So_HD"]), ky=x["Ky_hieu_HD"], ngay=x["Ngay_HD"], mh=x["Mat_hang"],
                    gt=float(x["GT_chua_thue"] or 0), thue=float(x["Thue_GTGT"] or 0), nam=int(x["Nam"]), src="Chỉ HĐĐT")
        hit = [i for i in by_key.get((so_(x["So_HD"]), line["mst"]), []) if not used[i]]
        if hit:
            for i in hit:
                used[i] = True
            line["src"] = "Chung"
            line["mh"] = line["mh"] or bk[hit[0]]["Mat_hang"]
        else:
            pending.append(line)
        lines.append(line)
    for line in pending:
        for i in by_amt.get((str(line["ngay"])[:10], round(line["gt"])), []):
            if not used[i] and (dig(bk[i]["MST_chuan"]) == line["mst"] or so_(bk[i]["So_HD"]) == so_(line["so"])):
                used[i] = True
                line["src"] = "Chung (bảng kê ghi khác số hoặc MST)"
                line["mh"] = line["mh"] or bk[i]["Mat_hang"]
                break
    for i, x in enumerate(bk):
        if not used[i]:
            lines.append(dict(mst=dig(x["MST_chuan"]), ten=x["Ten_DoiTac"], so=str(x["So_HD"] or ""), ky=None, ngay=x["Ngay_HD"], mh=x["Mat_hang"],
                              gt=float(x["GT_chua_thue"] or 0), thue=float(x["Thue_GTGT"] or 0), nam=int(x["Nam"]), src="Chỉ bảng kê"))
    sup = {}
    for x in lines:
        s = sup.setdefault(x["mst"], dict(mst=x["mst"], ten=x["ten"], n=0, y2024=0.0, y2025=0.0, thue=0.0, one=0, lines=[]))
        s["ten"] = s["ten"] or x["ten"]
        s["n"] += 1
        s[f"y{x['nam']}"] += x["gt"]
        s["thue"] += x["thue"]
        s["one"] += x["src"].startswith("Chỉ")
        s["lines"].append(x)
    for s in sup.values():
        s["total"] = s["y2024"] + s["y2025"]
    return sup


sup = suppliers()
rec = rn.match(set(sup) | {NNT} | {m[:10] for m in sup})
f0 = {m: [x for x in rec.get(m, []) if x["role"] == "F0"] for m in sup}
f0 = {m: v for m, v in f0.items() if v}
parent = sorted(m for m in sup if len(m) > 10 and m not in f0 and any(x["role"] == "F0" for x in rec.get(m[:10], [])))
order = sorted(sup.values(), key=lambda s: (s["mst"] not in f0, -s["total"]))
stamp = lambda p: dt.datetime.fromtimestamp(Path(p).stat().st_mtime).strftime("%d/%m/%Y")
TEN = k.m.b.TEN
cell, header, section, clear = rn.cell, rn.header, rn.section, rn.clear
wn, w7 = wb["KQ2_NCC_mua_vao"], wb["IN07_NCC_CanhBao"]
clear(wn)
clear(w7)
from openpyxl.worksheet.views import Selection
for sheet in (wn, w7):
    sheet.sheet_view.pane = None
    sheet.sheet_view.selection = [Selection(activeCell='A1', sqref='A1')]
NCOL = 13
cell(wn, "A1", "ĐỐI CHIẾU CÔNG TY ĐANG XÉT VÀ DANH SÁCH MUA VÀO", True, rn.NAVY, size=14, border=False)
cell(wn, "A2", f"{TEN} - MST {NNT} | Kỳ 2024-2025 | Sổ CVCBRR sửa {stamp(mr.F_CV)}; sổ công an sửa {stamp(mr.F_CA)}", border=False)
cell(wn, "A3", "Nguyên tắc: (I) so công ty đang xét với F0, F1, danh sách công an; (III) so danh sách mua vào CHỈ với sheet F0 của sổ theo dõi "
               "công văn cảnh báo rủi ro. Khớp theo MST. Kết quả là cờ tra cứu, chưa phải kết luận.", border=False)
section(wn, 5, "I. ĐỐI CHIẾU CÔNG TY ĐANG XÉT", NCOL)
header(wn, 6, ["STT", "Danh sách đối chiếu", "Kết quả", "Số công văn", "Ngày", "Cơ quan / Nội dung"])
for i, (name, roles) in enumerate((("F0 (sổ CVCBRR, sheet F0)", ("F0",)), ("F1 (sổ CVCBRR, sheet F1: bên mua hoặc bên bán)", ("F1 (bên mua)", "F0 (cột bên bán sheet F1)")),
                                   ("Danh sách công an", ("Công an",)))):
    r = 7 + i
    hit = [x for x in rec.get(NNT, []) if x["role"] in roles]
    vals = [i + 1, name, "CÓ TÊN" if hit else "Không có tên", "; ".join(x["cv"] for x in hit) or None, "; ".join(x["ngay"] for x in hit) or None,
            "; ".join(f"{x['cq']} {x['nd']}" for x in hit) or None]
    tone = rn.RED if hit else rn.GREEN
    for c, v in enumerate(vals, 1):
        cell(wn, (r, c), v, c == 3, tone[1] if c == 3 else "000000", tone[0] if c == 3 else None, wrap=c in (4, 6))

first = 19
last = first + len(order) - 1
rng = lambda c: f"${c}${first}:${c}${last}"
section(wn, 11, "II. TỔNG HỢP", NCOL)
header(wn, 12, ["STT", "Chỉ tiêu", "Số NCC", "Giá trị mua chưa thuế", "Tỷ trọng", "Cờ / Ngưỡng", "Ngưỡng"])
summary = [
    (13, "Tổng nhà cung cấp mua vào", f"=COUNTA({rng('B')})", f"=SUM({rng('G')})", None, None, None),
    (14, "Nhà cung cấp thuộc F0 (HD01, HD03; ngưỡng P13)", f'=COUNTIF({rng("J")},"Có")', f'=SUMIF({rng("J")},"Có",{rng("G")})', "=D14/$D$13",
     '=IF(E14>$G$14,"Vượt ngưỡng","Không vượt")', 0.05),
    (15, "5 nhà cung cấp lớn nhất (HD04; ngưỡng P14)", 5, "=" + "+".join(f"LARGE({rng('G')},{i})" for i in range(1, 6)), "=D15/$D$13",
     '=IF(E15>$G$15,"Vượt ngưỡng","Không vượt")', 0.5),
]
for i, (r, name, c_, d_, e_, f_, th_) in enumerate(summary):
    for col, v, fmt in zip("ABCDEFG", (i + 1, name, c_, d_, e_, f_, th_), (None, None, "#,##0", "#,##0", "0.00%", None, "0%")):
        cell(wn, f"{col}{r}", v, col == "F", fmt=fmt)

section(wn, 17, "III. DANH SÁCH MUA VÀO SO VỚI SHEET F0 (mỗi nhà cung cấp một dòng; trúng F0 xếp đầu, còn lại theo giá trị giảm dần)", NCOL)
header(wn, 18, ["STT", "MST người bán", "Tên người bán", "Số HĐ", "Mua 2024", "Mua 2025", "Tổng chưa thuế", "Thuế GTGT", "Tỷ trọng",
                "Thuộc F0?", "Số công văn F0", "Ngày công văn", "Số HĐ chỉ ở một nguồn"])
for i, s in enumerate(order):
    r = first + i
    hit = f0.get(s["mst"], [])
    vals = [i + 1, s["mst"], s["ten"], s["n"], s["y2024"], s["y2025"], f"=E{r}+F{r}", s["thue"], f"=G{r}/$D$13", "Có" if hit else "Không",
            "; ".join(x["cv"] for x in hit if x["cv"]) or None, "; ".join(x["ngay"] for x in hit if x["ngay"]) or None, s["one"]]
    fmts = [None, "@", None, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.00%", None, None, None, "#,##0"]
    for c, (v, fmt) in enumerate(zip(vals, fmts), 1):
        cell(wn, (r, c), v, fmt=fmt)
        if hit and c in (2, 3, 10):
            wn.cell(r, c).fill = openpyxl.styles.PatternFill("solid", fgColor=rn.RED[0])
            wn.cell(r, c).font = Font(name="Times New Roman", size=10, bold=True, color=rn.RED[1])
for c, w in enumerate((6, 44, 60, 14, 19, 17, 18, 16, 10, 12, 28, 16, 12), 1):
    wn.column_dimensions[get_column_letter(c)].width = w
wn.freeze_panes = "D19"
wn.auto_filter.ref = f"A18:M{last}"

# IN07
cell(w7, "A1", "IN07 - KẾT QUẢ TRA CỨU SỔ CẢNH BÁO RỦI RO", True, rn.NAVY, size=14, border=False)
cell(w7, "A2", f"{TEN} - MST {NNT} | Sổ CVCBRR sửa {stamp(mr.F_CV)}; sổ công an sửa {stamp(mr.F_CA)}", border=False)
section(w7, 4, "A. CÔNG TY ĐANG XÉT (tra F0, F1, danh sách công an)", 10)
header(w7, 5, ["STT", "Danh sách", "Nguồn (sổ, sheet)", "Số công văn", "Ngày", "Cơ quan ban hành", "Nội dung", "MST liên quan"])
r = 6
mine = rec.get(NNT, [])
if not mine:
    cell(w7, (r, 1), None)
    cell(w7, (r, 2), "Không có bản ghi nào trong F0, F1 và danh sách công an", fill=rn.GREEN[0], color=rn.GREEN[1], bold=True)
    r += 1
for i, x in enumerate(mine, 1):
    for c, v in enumerate([i, x["role"], x["src"], x["cv"], x["ngay"], x["cq"], x["nd"], x["other"]], 1):
        cell(w7, (r, c), v or None, wrap=True)
    r += 1
r += 1
section(w7, r, "B. NHÀ CUNG CẤP MUA VÀO TRÙNG SHEET F0", 10)
header(w7, r + 1, ["STT", "MST", "Tên nhà cung cấp", "Số công văn", "Ngày", "Cơ quan ban hành", "Nội dung", "Số HĐ", "Giá trị mua chưa thuế", "Cán bộ xác nhận"])
r += 2
if not f0:
    cell(w7, (r, 2), "Không có")
    cell(w7, (r, 3), f"Không nhà cung cấp nào trong {len(sup)} nhà cung cấp trùng MST với sheet F0", fill=rn.GREEN[0], color=rn.GREEN[1], bold=True)
    r += 1
n = 0
for s in order:
    for x in f0.get(s["mst"], []):
        n += 1
        for c, v in enumerate([n, s["mst"], s["ten"], x["cv"], x["ngay"], x["cq"], x["nd"], s["n"], s["total"], None], 1):
            cell(w7, (r, c), v or None, wrap=c in (3, 6, 7), fmt="@" if c == 2 else "#,##0" if c in (8, 9) else None)
        r += 1
if f0:
    r += 1
    section(w7, r, "C. HÓA ĐƠN MUA VÀO CỦA NHÀ CUNG CẤP TRÙNG F0", 10)
    header(w7, r + 1, ["STT", "MST", "Tên", "Ký hiệu", "Số HĐ", "Ngày", "Giá trị chưa thuế", "Thuế GTGT", "Mặt hàng", "Nguồn dữ liệu"])
    r += 2
    i = 0
    for s in order:
        if s["mst"] in f0:
            for x in s["lines"]:
                i += 1
                for c, v in enumerate([i, s["mst"], s["ten"], x["ky"], x["so"], x["ngay"], x["gt"], x["thue"], x["mh"], x["src"]], 1):
                    cell(w7, (r, c), v, wrap=c in (3, 9), fmt="dd/mm/yyyy" if c == 6 else "#,##0" if c in (7, 8) else "@" if c in (2, 5) else None)
                r += 1
for c, w in enumerate((6, 52, 52, 26, 14, 30, 50, 12, 20, 20), 1):
    w7.column_dimensions[get_column_letter(c)].width = w

# tổng hợp cờ
th = wb["KQ2_Tong_hop_co"]
N = "KQ2_NCC_mua_vao!"
th["C12"] = "NCC mua vào thuộc F0"
th["E12"] = "Thuộc F0 = Có"
th["F12"] = f"=COUNTA({N}{rng('J')})"
th["G12"] = f'=COUNTIF({N}{rng("J")},"Có")'
th["F13"] = f"=COUNT({N}{rng('M')})"
th["G13"] = f'=COUNTIF({N}{rng("M")},">0")'
th["G15"] = f'=COUNTIF({N}F14,"Vượt ngưỡng")'
th["G16"] = f'=COUNTIF({N}F15,"Vượt ngưỡng")'
th["C15"] = "Tỷ trọng mua từ NCC F0 so với P13"
wb.save(K21)

total = sum(s["total"] for s in sup.values())
print("NCC:", len(sup), "| trung sheet F0:", len(f0), "| NNT ban ghi:", len(mine), "| chi nhanh co MST goc trong F0:", parent)
print("tong mua:", f"{total:,.0f}", "| top5:", f"{sum(sorted((s['total'] for s in sup.values()), reverse=True)[:5]) / total:.2%}",
      "| chi bang ke:", sum(x["src"] == "Chỉ bảng kê" for s in sup.values() for x in s["lines"]))
for m in f0:
    print("  F0", m, sup[m]["ten"], sup[m]["total"])
