"""KQ2.2: kiểm TK 131/331 theo đối tượng và số dư gộp; sửa cờ TC20 dùng dư Có gộp 331."""
import re
import shutil
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path
import openpyxl
import xlrd
from openpyxl.styles import Alignment, Font
import build_kq22 as k
import build_kq21 as g
import build_kq3 as b3
import ncc_status as st

SCR = Path(__file__).parent
KQ22 = k.OUT / "KQ2.2_Phan_tich_ho_so_cty_3603403068_2024-2025_v2.xlsx"
F = k.m.F21
YEARS = (2024, 2025)
SHEET = "KQ2_CongNo_DoiTuong"
with open(KQ22, "r+b"):
    pass
if not (SCR / "KQ2.2_truoc_cong_no.xlsx").exists():
    shutil.copy2(KQ22, SCR / "KQ2.2_truoc_cong_no.xlsx")


def summary(path, acct):
    if path.suffix == ".xls":
        rows = [s.row_values(i) for s in xlrd.open_workbook(path).sheets() for i in range(s.nrows)]
    else:
        rows = [list(r) for s in openpyxl.load_workbook(path, data_only=True) for r in s.iter_rows(values_only=True)]
    out, total = [], None
    for r in rows:
        v = [x for x in r if x not in (None, "")]
        if len(v) == 9 and str(v[2]).split(".")[0] == acct:
            out.append(dict(ma=str(v[0]).strip(), ten=str(v[1]).strip(), so=[float(x) for x in v[3:]]))
        elif len(v) == 7 and str(v[0]).startswith(("Tổng", "Số dòng")):
            total = [float(x) for x in v[1:]]
    sums = [sum(x["so"][i] for x in out) for i in range(6)]
    assert total and all(abs(a - b) < 2 for a, b in zip(sums, total)), (path.name, sums, total)
    return out, sums


debt = {(y, a): summary(next(p for p in F.iterdir() if p.name.lower() == f"{y}_tong_hop_cong_no_phai_{n}{'.xls' if a == '131' else '.xlsx'}"), a)
        for y in YEARS for a, n in (("131", "thu"), ("331", "tra"))}


def xml_bs(path):
    out = {}
    for e in ET.parse(path).getroot().iter():
        if e.tag.split("}")[-1] != "SoCuoiNam":
            continue
        for c in e:
            m = re.fullmatch(r"ct(131|132|311|312)", c.tag.split("}")[-1])
            if m:
                out.setdefault(m.group(1), float(c.text))
    return out


co = {y: xml_bs(next(F.glob(f"{y}_*BCTC*.xml"))) for y in YEARS}
cqt = k.bctc()
so_cai = {y: k.m.parse_so_cai(k.m.find_file(k.m.F21, y, "s03b"), y) for y in YEARS}


# ---- hóa đơn điện tử theo đối tượng ----
def norm(s):
    s = str(s or "").upper()
    for a, b in (("TRÁCH NHIỆM HỮU HẠN", "TNHH"), ("MỘT THÀNH VIÊN", "MTV"), ("CỔ PHẦN", "CP"), ("THƯƠNG MẠI", "TM"), ("DỊCH VỤ", "DV")):
        s = s.replace(a, b)
    return re.sub(r"[\W_]+", "", s)


inv = {}
for chieu, name_col in (("MUA", "Ten_NB"), ("BAN", "Ten_NM")):
    d = defaultdict(lambda: dict(mst="", ten="", y=defaultdict(float)))
    for x in g.invoices(k.K11, "IN01_HDDT", chieu):
        mst = st.dig(x["MST_DoiTac_chuan"])
        e = d[mst or norm(x[name_col])]
        e["mst"], e["ten"] = mst, e["ten"] or x[name_col]
        e["y"][int(x["Nam"])] += float(x["GT_chua_thue"] or 0) + float(x["Thue_GTGT"] or 0)
    inv[chieu] = d


ALIAS = {"OH": "0318328265"}  # mã nội bộ chữ: Oanh Hải CO.LTD (số tiền 2024, 2025 khớp hóa đơn)


def match(row, chieu):
    if row["ma"] in ALIAS:
        return [e for e in inv[chieu].values() if e["mst"] == ALIAS[row["ma"]]]
    code = re.sub(r"\D", "", row["ma"])
    hit = [e for e in inv[chieu].values() if e["mst"] and (e["mst"] == code or norm(e["ten"]) == norm(row["ten"]))]
    if not hit and len(code) >= 5 and re.fullmatch(r"[\d-]+", row["ma"]):
        hit = [e for e in inv[chieu].values() if e["mst"].endswith(code)]
    return hit


# ---- người bán trả lại tiền (thu quỹ / ngân hàng ghi Có 331) ----
back, back_of = [], defaultdict(float)
for y in YEARS:
    for t in so_cai[y]["331"]["txn"]:
        if not (t["co"] and str(t["tkdu"]).startswith("11")):
            continue
        cand = [x for x in debt[(y, "331")][0] if norm(x["ten"]) in norm(t["dg"])]
        cand = cand or [x for x in debt[(y, "331")][0] if abs(x["so"][3] - t["co"]) < 2]
        cand = cand or [x for x in debt[(y, "331")][0] if abs(x["so"][0] - t["co"]) < 2]
        if len(cand) == 1:
            back_of[(y, cand[0]["ma"])] += t["co"]
        back.append([t["ct"], t["gs"], t["co"], f"{t['dg']} (đối ứng TK {t['tkdu']})",
                     cand[0]["ten"] if len(cand) == 1 else "Chưa xác định được", None])


def rows_for(acct, y):
    chieu = "BAN" if acct == "131" else "MUA"
    prev = {x["ma"]: x["so"] for x in debt[(y - 1, acct)][0]} if y - 1 in YEARS else {}
    out = []
    for x in debt[(y, acct)][0]:
        dkn, dkc, psn, psc, ckn, ckc = x["so"]
        hit = match(x, chieu)
        hd = sum(e["y"].get(y, 0) for e in hit) if hit else None
        returned = back_of.get((y, x["ma"]), 0) if acct == "331" else 0
        ghi = psn if acct == "131" else psc - returned
        diff = None if hd is None else ghi - hd
        flags = []
        if returned:
            flags.append(f"Người bán trả lại tiền {returned:,.0f}".replace(",", "."))
        if (ckn or ckc) and not psn and not psc:
            flags.append("Dư treo, không phát sinh trong năm")
        if acct == "131":
            if ckc and not hd:
                flags.append("Nhận trước tiền, trong năm không thấy HĐ bán")
            if diff is not None and abs(diff) > 1000:
                flags.append("PS Nợ khác HĐĐT bán")
            if psn and not hd and not psc and dkc:
                flags.append("Trả lại tiền ứng trước, không xuất HĐ")
        else:
            if ckn and not hd:
                flags.append("Trả trước người bán, trong năm không thấy HĐ mua")
            if diff is not None and diff > 1000:
                flags.append("PS Có (trừ tiền trả lại) lớn hơn HĐĐT mua")
            if ckc and not psn:
                flags.append("Còn nợ, trong năm chưa thanh toán")
        if prev.get(x["ma"]) and (abs(prev[x["ma"]][4] - dkn) > 1 or abs(prev[x["ma"]][5] - dkc) > 1):
            flags.append("Số đầu năm khác số cuối năm trước")
        out.append([y, x["ma"], x["ten"], dkn, dkc, psn, psc, ckn, ckc, hd, returned, "; ".join(flags) or None])
    out.sort(key=lambda r: -(r[7] + r[8] + r[5] / 1000))
    return out


# ---- chi tiền mặt đối ứng 131 ----
cash = defaultdict(float)
for x in k.load(k.K12, "IN10_Chi_tien_mat"):
    if str(x["TK_doi_ung"]).startswith("131"):
        cash[(x["Ngay_CT"], x["So_phieu_chi"], x["Dien_giai"])] += float(x["So_tien"])
refund = []
for (day, so, dg), amt in sorted(cash.items(), key=lambda kv: kv[0][0]):
    y = day.year
    cand = [x["ten"] for x in debt[(y, "131")][0] if abs(x["so"][2] - amt) < 1 or abs(x["so"][1] - amt) < 1]
    if not cand:  # trả phần còn lại sau khi trừ hóa đơn đã xuất
        for x in debt[(y, "131")][0]:
            billed = sum(e["y"].get(y, 0) for e in match(x, "BAN"))
            if billed and abs(x["so"][2] - billed - amt) < 1:
                cand.append(f"{x['ten']} (PS Nợ trừ HĐĐT)")
    refund.append([so, day, amt, dg, "; ".join(cand) or "Chưa xác định được theo số tiền", None])

# ---- ghi sheet ----
wb = openpyxl.load_workbook(KQ22)
if SHEET in wb.sheetnames:
    old = wb[SHEET]
    typed = [c.coordinate for row in old.iter_rows() for c in row
             if c.column == 6 and isinstance(c.value, str) and c.row > 1 and old.cell(c.row, 1).value and str(old.cell(c.row, 1).value)[:2] in ("PC", "PT", "NT")
             and c.value != "Giải trình của NNT"]
    assert not typed, ("cot giai trinh da co noi dung", typed)
    del wb[SHEET]
ws = wb.create_sheet(SHEET, wb.sheetnames.index("KQ2_Cong_no_Tien_mat") + 1)
b3.title(ws, f"CÔNG NỢ 131/331 THEO SỐ DƯ GỘP VÀ TỪNG ĐỐI TƯỢNG - MST {k.m.b.MST} - kỳ {k.m.b.KY}",
         "Nguồn: Tổng hợp công nợ phải thu, phải trả (thư mục 2.1), sổ cái, BCTC, HĐĐT. Cờ là dấu hiệu cần xác minh, chưa phải kết luận.")


def section(r, text):
    ws.cell(r, 1, text).font = b3.font(True, "1F4E78")
    return r + 1


r = section(4, "A. Số dư cuối năm: đối chiếu tổng hợp công nợ, sổ cái, BCTC công ty (ký 15/09/2026) và BCTC trong dữ liệu cơ quan thuế")
data = []
for y in YEARS:
    s131, s331 = debt[(y, "131")][1], debt[(y, "331")][1]
    L131, L331 = so_cai[y]["131"]["ck"], so_cai[y]["331"]["ck"]
    for label, code, val, net in (("131 dư Nợ (phải thu khách hàng)", "131", s131[4], None), ("131 dư Có (người mua trả trước)", "312", s131[5], None),
                                  ("331 dư Nợ (trả trước người bán)", "132", s331[4], None), ("331 dư Có (phải trả người bán)", "311", s331[5], None)):
        row = 6 + len(data)
        data.append([y, label, code, val, co[y][code], f"=D{row}-E{row}", cqt[(y, "CDKT", code)], f"=D{row}-G{row}"])
    assert abs((s131[4] - s131[5]) - (L131[0] - L131[1])) < 2 and abs((s331[4] - s331[5]) - (L331[0] - L331[1])) < 2, (y, "lech so cai")
r = b3.table(ws, r, ["Năm", "Chỉ tiêu", "Mã BCTC", "Tổng hợp công nợ", "BCTC công ty", "Chênh", "BCTC ở cơ quan thuế", "Chênh"],
             data, (10, 20, 52, 18, 18, 18, 18, 18, 18, 18, 18, 52), money=(4, 5, 6, 7, 8))
ws.cell(r - 1 if ws.cell(r - 1, 1).value is None else r, 1,
        "Số thuần (dư Nợ trừ dư Có) của tổng hợp công nợ khớp sổ cái 131 và 331 cả hai năm.").font = Font(name="Times New Roman", size=10, italic=True)

stats = {}
for acct, title in (("131", "B. Phải thu khách hàng - TK 131 (HĐĐT bán gồm thuế)"), ("331", "C. Phải trả người bán - TK 331 (HĐĐT mua gồm thuế)")):
    r = section(r + 1, title)
    data = rows_for(acct, 2024) + rows_for(acct, 2025)
    first = r + 1
    for i, row in enumerate(data):
        n = first + i
        row[10] = f'=IF(J{n}="","",F{n}-J{n})' if acct == "131" else f'=IF(J{n}="","",G{n}-{round(row[10])}-J{n})'
    r = b3.table(ws, r, ["Năm", "Mã đối tượng", "Tên đối tượng", "Dư Nợ đầu năm", "Dư Có đầu năm", "Phát sinh Nợ", "Phát sinh Có",
                         "Dư Nợ cuối năm", "Dư Có cuối năm", "HĐĐT trong năm", "PS Nợ - HĐĐT" if acct == "131" else "PS Có - tiền trả lại - HĐĐT", "Dấu hiệu"],
                 data, (10, 20, 52, 18, 18, 18, 18, 18, 18, 18, 18, 52), money=(4, 5, 6, 7, 8, 9, 10, 11))
    for n in range(first, first + len(data)):
        ws.cell(n, 2).number_format = "@"
        if ws.cell(n, 12).value:
            ws.cell(n, 12).fill = openpyxl.styles.PatternFill("solid", fgColor="FCE4D6")
    stats[acct] = data

r = section(r + 1, "D. Chi tiền mặt đối ứng TK 131 (trả lại tiền cho khách hàng)")
first = r + 1
r = b3.table(ws, r, ["Số phiếu", "Ngày", "Số tiền", "Nội dung trên sổ quỹ", "Khách hàng có số tiền trùng khớp", "Giải trình của NNT"],
             refund, (10, 20, 52, 18, 18, 18), money=(3,))
for n in range(first, first + len(refund)):
    ws.cell(n, 2).number_format = "dd/mm/yyyy"
    ws.cell(n, 3).number_format = "#,##0"
r = section(r + 1, "E. Thu tiền đối ứng Có TK 331 (người bán trả lại tiền, theo sổ cái)")
first = r + 1
r = b3.table(ws, r, ["Số chứng từ", "Ngày", "Số tiền", "Nội dung trên sổ", "Người bán có số tiền trùng khớp", "Giải trình của NNT"],
             back, (10, 20, 52, 18, 18, 18), money=(3,))
for n in range(first, first + len(back)):
    ws.cell(n, 2).number_format = "dd/mm/yyyy"
    ws.cell(n, 3).number_format = "#,##0"
for c, w in zip("ABCDEFGHIJKL", (10, 30, 52, 22, 36, 18, 20, 18, 18, 18, 18, 56)):
    ws.column_dimensions[c].width = w
for row in ws.iter_rows(min_row=5):
    ws.row_dimensions[row[0].row].height = None
    for c in row:
        c.alignment = Alignment(wrap_text=not str(c.value or "").startswith(("A. ", "B. ", "C. ", "D. ", "E. ", "Số thuần")), vertical="top",
                                horizontal=c.alignment.horizontal)
for row in ws.iter_rows():
    for c in row:
        if isinstance(c.value, str) and c.value.startswith("="):
            c.number_format = "#,##0"
ws.column_dimensions["D"].width = 34
ws.freeze_panes = "A5"
ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 8
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0

# ---- sửa cờ TC20: dư Có gộp ----
m = wb["KQ2_Cong_no_Tien_mat"]
assert m["A8"].value == 2024 and m["A9"].value == 2025, (m["A8"].value, m["A9"].value)
m["L7"] = "Dư Có gộp CK 331 / Doanh thu thuần"
for row, y in ((8, 2024), (9, 2025)):
    gross = debt[(y, "331")][1][5]
    m[f"L{row}"] = f'=IF(OR(K{row}="",K{row}=0),"",{round(gross)}/K{row})'
    m[f"L{row}"].number_format = "0.00%"
m["A18"] = ("Cột E, I là số thuần theo sổ cái (âm ở TK 131 là dư Có, âm ở TK 331 là dư Nợ). Cờ TC20 dùng dư Có gộp TK 331 theo tổng hợp "
            f"công nợ; chi tiết ở sheet {SHEET}.")
print("J8:", m["J8"].value)
wb.save(KQ22)

for acct, data in stats.items():
    for y in YEARS:
        rows = [x for x in data if x[0] == y]
        print(acct, y, "doi tuong", len(rows), "| co HDDT", sum(x[9] is not None for x in rows), "| co dau hieu", sum(bool(x[11]) for x in rows))
        flags = defaultdict(lambda: [0, 0.0])
        for x in rows:
            for f in (x[11] or "").split("; "):
                if f:
                    flags[f][0] += 1
                    flags[f][1] += x[7] + x[8] if ("Dư" in f or "trước" in f or "Còn" in f) else (x[5] if acct == "131" else x[6])
        for f, (n, v) in flags.items():
            print("      ", n, f, f"{v:,.0f}")
        for x in sorted(rows, key=lambda x: -x[8])[:3]:
            print("      du Co lon:", x[2][:50], f"{x[8]:,.0f}", "|", x[11])
for x in refund:
    print("chi", x[0], f"{x[2]:,.0f}", x[4][:60])
for y in YEARS:
    print("tra cho khach (quy)", y, f"{sum(x[2] for x in refund if x[1].year == y):,.0f}", sum(x[1].year == y for x in refund),
          "| nguoi ban tra lai", y, f"{sum(x[2] for x in back if x[1].year == y):,.0f}", sum(x[1].year == y for x in back),
          "| chua xac dinh", sum(x[1].year == y and x[4].startswith("Chưa") for x in back))
for x in back:
    print("  thu", x[0], f"{x[2]:,.0f}", x[4][:44], "|", x[3][:60])
print("gross 331:",[debt[(y, '331')][1][5] for y in YEARS])
