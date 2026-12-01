"""Điền Phần II (và ghi chú Phần III) của KQ2_TNCN_LD2 từ tra cứu đa nguồn. Chạy sau khi đã chèn dòng bằng Excel."""
import json
import shutil
from collections import defaultdict
from copy import copy
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import build_kq22 as k
import tncn_data
from tncn_multi import fold

SCR = Path(__file__).parent
DST = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
data = json.loads((SCR / "multi.json").read_text(encoding="utf-8"))
look, issues = data["lookup"], data["issues"]
THIN = Side(style="thin", color="A6A6A6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FIRST = 24
EXTRA = max(0, len(look) - 25)
LAST = FIRST + max(len(look), 25) - 1

bad = {(i["nam"], i["cccd"]) for i in issues}
look.sort(key=lambda p: (p["nam"], (p["nam"], p["cccd"]) not in bad, p["noi_khac"] <= 0, fold(p["ten"])))


def put(ws, ref, v, fmt=None, bold=False, color="000000", fill=None, wrap=False):
    c = ws[ref]
    c.value = v
    c.font = Font(name="Times New Roman", size=10, bold=bold, color=color)
    c.alignment = Alignment(wrap_text=wrap, vertical="center")
    c.border = BORDER
    c.fill = PatternFill("solid", fgColor=fill) if fill else PatternFill()
    c.number_format = fmt or "General"


wb = openpyxl.load_workbook(DST)
ws = wb["KQ2_TNCN_LD2"]
assert str(ws["B23"].value).startswith("MST cá nhân") and str(ws[f"A{50 + EXTRA}"].value).startswith("PHẦN III"), ws[f"A{50 + EXTRA}"].value
for i, p in enumerate(look):
    r = FIRST + i
    flag = (p["nam"], p["cccd"]) in bad
    tone = "F8CBAD" if flag else "FFF2CC" if p["noi_khac"] > 0 else None
    vals = [p["nam"], p["mst"], p["ten"], p["cccd"], "; ".join(p["ct_khac"]) or "Chỉ tại đơn vị đang xét", "; ".join(p["mst_khac"]) or None,
            "; ".join(p["cqt_khac"]) or None, p["tai_nnt"], p["noi_khac"]]
    fmts = ["0", "@", None, "@", None, "@", None, "#,##0", "#,##0"]
    for col, v, fmt in zip("ABCDEFGHI", vals, fmts):
        put(ws, f"{col}{r}", v, fmt, fill=tone if col in "ABCD" else None, wrap=col in "EFG")
    put(ws, f"J{r}", f'=IF(COUNT(H{r},I{r})=0,"",N(H{r})+N(I{r}))', "#,##0")
    put(ws, f"K{r}", p["giam"], "#,##0")
    put(ws, f"L{r}", p["bh"], "#,##0")
    put(ws, f"M{r}", p["thue"], "#,##0")
    ws[f"N{r}"] = f'=IF(H{r}="","",IF(I{r}="","Chưa đủ nguồn",IF(I{r}>0,"Có","Không")))'
    ws[f"N{r}"].font = Font(name="Times New Roman", size=10)
    ws[f"N{r}"].border = BORDER
    ws.row_dimensions[r].height = max(15, 13 * max(1, len(p["ct_khac"])))

texts = []
for i in issues:
    texts.append(f"{i['nam']}: quyết toán công ty ghi {i['ten']} (CCCD {i['cccd']}, MST {i['mst']}, {i['tnct']:,.0f}) nhưng tra cứu ghi CCCD này là {i['tra_cuu']}"
                 .replace(",", "."))
note_row = LAST + 1
put(ws, f"A{note_row}", "CẢNH BÁO ĐỊNH DANH: " + " | ".join(texts) + ". Cần xác minh người nhận thu nhập thực tế.", bold=True, color="9C0006")
ws[f"A{note_row}"].border = Border()
ws["A21"].value = ("Nguồn: Phần I và III từ quyết toán 05/QTT-TNCN, phụ lục 05-1, 05-2 bản nộp sau cùng; Phần II từ tra cứu thu nhập đa nguồn "
                   "(thư mục 3.3, tệp 2024.XLSX, 2025.XLSX). Họ tên và CCCD chưa che để đối chiếu được; giảm trừ là số tổng của cá nhân trong năm.")

# ---------- Phần III: tên theo từng năm, còn phải nộp, cảnh báo ----------
xml = tncn_data.collect()
names = defaultdict(dict)
for y in (2024, 2025):
    for x in xml[y]["a"] + xml[y]["c"]:
        names[x["cccd"] or x["mst"] or x["ten"]][y] = x["ten"]
due = defaultdict(dict)
for p in look:
    due[p["cccd"]][p["nam"]] = (p["con_pn"], p["noi_khac"])
start3 = 52 + EXTRA
count = 0
r = start3
while isinstance(ws[f"A{r}"].value, (int, float)):
    cccd = str(ws[f"D{r}"].value or "")
    base = str(ws[f"N{r}"].value or "").split(" | Tra cứu")[0].split(" | CHÚ Ý")[0]
    extra = []
    d = due.get(cccd, {})
    if any(v[0] > 0 for v in d.values()):
        extra.append("Tra cứu còn phải nộp: " + "; ".join(f"{y}: {v[0]:,.0f}".replace(",", ".") for y, v in sorted(d.items()) if v[0] > 0))
    nm = names.get(cccd, {})
    issue = [i for i in issues if i["cccd"] == cccd]
    if len({fold(v) for v in nm.values()}) > 1 or issue:
        who = "; ".join(f"{y}: {v}" for y, v in sorted(nm.items()))
        extra.insert(0, f"CHÚ Ý: cùng CCCD ghi tên khác nhau theo năm ({who}). Dòng này cộng cả hai tên" if len(nm) > 1 else
                     f"CHÚ Ý: tra cứu ghi CCCD này là {issue[0]['tra_cuu']}")
        for col in "BCD":
            ws[f"{col}{r}"].fill = PatternFill("solid", fgColor="F8CBAD")
        count += 1
    ws[f"N{r}"].value = base + ("".join(" | " + e if e.startswith("CHÚ Ý") else " | " + e for e in extra) if extra else "")
    ws[f"N{r}"].alignment = Alignment(wrap_text=True, vertical="center")
    if extra:
        ws.row_dimensions[r].height = max(15, 13 * (len(str(ws[f"N{r}"].value)) // 95 + 1))
    r += 1
for col, w in (("E", 46), ("F", 18), ("G", 30)):
    ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, w)
wb.save(DST)
print("Phan II:", len(look), "dong (nguoi-nam) | co noi khac:", sum(p["noi_khac"] > 0 for p in look), "| canh bao dinh danh:", len(issues),
      "| dong Phan III danh dau:", count)
