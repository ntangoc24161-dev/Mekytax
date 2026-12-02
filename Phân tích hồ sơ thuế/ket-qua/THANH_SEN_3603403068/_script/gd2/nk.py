"""Đối chiếu nhập kho (XNT) với sổ chi tiết mua hàng và HĐĐT / bảng kê. Chạy với tham số 'ghi' mới ghi file."""
import datetime as dt
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
import openpyxl
import xlrd
import build_kq22 as k
import build_kq21 as g
import ncc_status as st

YEARS = (2024, 2025)
F = k.m.F21


def num(v):
    return float(v) if isinstance(v, (int, float)) else float(str(v).replace(",", "")) if str(v or "").strip() else 0.0


def day(v):
    if isinstance(v, dt.datetime):
        return v.date()
    try:
        return dt.datetime.strptime(str(v)[:10], "%d/%m/%Y").date()
    except ValueError:
        return None


def so_(v):
    s = str(v or "").strip()
    s = s[:-2] if s.endswith(".0") else s
    return re.sub(r"\D", "", s).lstrip("0")


def purchases(y):
    p = next(x for x in F.iterdir() if x.name.lower().startswith(f"{y}_so_chi_tiet_mua_hang"))
    if p.suffix == ".xls":
        rows = [s.row_values(i) for s in xlrd.open_workbook(p).sheets() for i in range(s.nrows)]
    else:
        rows = [list(r) for r in openpyxl.load_workbook(p, data_only=True).active.iter_rows(values_only=True)]
    head = next(r for r in rows if "Mã hàng" in r)
    col = {str(v).strip(): i for i, v in enumerate(head) if v}
    out, total = [], None
    for r in rows:
        if str(r[0] or "").startswith("Số dòng"):
            total = [num(x) for x in r[1:] if isinstance(x, (int, float))]
        d = day(r[col["Ngày hạch toán"]]) if len(r) > col["Giá trị mua"] else None
        if not d:
            continue
        get = lambda n: r[col[n]]
        out.append(dict(nam=y, ngay=d, ct=str(get("Số chứng từ")), ngay_hd=day(get("Ngày hóa đơn")), so=str(get("Số hóa đơn") or "").strip(),
                        ten=str(get("Tên nhà cung cấp") or ""), mst=st.dig(get("Mã số thuế") or ""), ma=str(get("Mã hàng") or "").strip(),
                        hang=str(get("Tên hàng") or ""), dvt=str(get("ĐVT") or ""), sl=num(get("Số lượng mua")), gia=num(get("Đơn giá")),
                        gt=num(get("Giá trị mua")), ck=num(get("Chiết khấu")), sl_tra=num(get("Số lượng trả lại")), gt_tra=num(get("Giá trị trả lại"))))
    return out, total, p.name


stock = defaultdict(lambda: dict(ten="", sl=0.0, gt=0.0))
for x in k.load(k.K12, "IN09_Kho_GiaThanh"):
    ma, _, ten = str(x["Nhom_hang"]).partition("|")
    e = stock[(int(x["Nam"]), ma.strip())]
    e["ten"] = ten.strip()
    e["sl"] += x["Nhap_SL"] or 0
    e["gt"] += x["Nhap_TT"] or 0
codes = {ma for _, ma in stock}

pur = []
for y in YEARS:
    rows, total, name = purchases(y)
    print(y, name, "dong", len(rows), "| tong GT", f"{sum(r['gt'] for r in rows):,.0f}", "| dong tong cua file", [f"{t:,.0f}" for t in total or []])
    pur += rows

so_cai = {y: k.m.parse_so_cai(k.m.find_file(F, y, "s03b"), y) for y in YEARS}
posted = defaultdict(set)
for y in YEARS:
    for acct, a in so_cai[y].items():
        if str(acct).startswith(("13", "33", "11", "9")):
            continue
        for t in a["txn"]:
            if t["no"]:
                posted[(y, t["ct"])].add(str(acct)[:3])
for r in pur:
    r["tk"] = "+".join(sorted(posted.get((r["nam"], r["ct"]), []))) or None
direct = [r for r in pur if r["ma"] in codes and r["tk"] and "152" not in r["tk"]]

# ---- A. theo mã hàng ----
buy = defaultdict(lambda: dict(sl=0.0, gt=0.0, sl_tra=0.0, gt_tra=0.0, ck=0.0, ten="", ct=Counter()))
for r in pur:
    if r["ma"] in codes and "152" in (r["tk"] or ""):
        e = buy[(r["nam"], r["ma"])]
        for f in ("sl", "gt", "sl_tra", "gt_tra", "ck"):
            e[f] += r[f]
        e["ten"] = r["hang"]
items = []
for key in sorted(set(k_ for k_, v in stock.items() if v["sl"] or v["gt"]) | set(buy)):
    s, b = stock.get(key, dict(ten="", sl=0, gt=0)), buy.get(key)
    bsl, bgt = (b["sl"], b["gt"] - b["ck"]) if b else (0, 0)
    if abs(s["sl"] - bsl) > 0.001 or abs(s["gt"] - bgt) > 1000:
        why = "Có nhập kho, không thấy trong sổ mua hàng" if not b else ("Có mua, không thấy nhập kho" if not (s["sl"] or s["gt"]) else
                                                                      "Lệch số lượng" if abs(s["sl"] - bsl) > 0.001 else "Lệch giá trị")
        items.append(dict(nam=key[0], ma=key[1], ten=s["ten"] or b["ten"], sl_kho=s["sl"], gt_kho=s["gt"], sl_mua=bsl, gt_mua=bgt, why=why))
for y in YEARS:
    keys = [key for key in stock if key[0] == y and (stock[key]["sl"] or stock[key]["gt"])]
    bad = [x for x in items if x["nam"] == y]
    print(y, "ma co nhap", len(keys), "| ma lech", len(bad), dict(Counter(x["why"] for x in bad)),
          "| GT nhap kho", f"{sum(stock[key]['gt'] for key in keys):,.0f}",
          "| GT mua cac ma kho", f"{sum(v['gt'] - v['gt_tra'] - v['ck'] for key, v in buy.items() if key[0] == y):,.0f}",
          "| GT mua ma ngoai kho", f"{sum(r['gt'] for r in pur if r['nam'] == y and r['ma'] not in codes):,.0f}")

# ---- B. theo hóa đơn ----
hddt, bk = defaultdict(list), defaultdict(list)
for x in g.invoices(k.K11, "IN01_HDDT", "MUA"):
    hddt[(st.dig(x["MST_DoiTac_chuan"]), so_(x["So_HD"]))].append((st.to_date(x["Ngay_HD"]), float(x["GT_chua_thue"] or 0)))
for x in g.invoices(k.K12, "IN02_BangKe", "MUA"):
    bk[(st.dig(x["MST_chuan"]), so_(x["So_HD"]))].append((st.to_date(x["Ngay_HD"]), float(x["GT_chua_thue"] or 0)))
group = defaultdict(list)
for r in pur:
    group[(r["nam"], r["mst"], so_(r["so"]), r["ngay_hd"])].append(r)


def pick(src, mst, so, d):
    cand = src.get((mst, so), [])
    same = [v for v in cand if v[0] == d]
    use = same or ([v for v in cand if v[0] and d and v[0].year == d.year])
    return (sum(v[1] for v in use), use[0][0]) if use else None


def other(src, so, d, value):
    """Cùng số và ngày nhưng MST ghi khác trên sổ, hoặc cùng ngày và cùng tiền."""
    for (mst_, so2), vals in src.items():
        same = [v for v in vals if v[0] == d]
        if same and abs(sum(v[1] for v in same) - value) <= 1000:
            return sum(v[1] for v in same), d
    return None


invs, tally = [], defaultdict(lambda: defaultdict(lambda: [0, 0.0]))
for (y, mst, so, d), lines in group.items():
    value = sum(r["gt"] - r["ck"] - r["gt_tra"] for r in lines)
    to_stock = sum(r["gt"] - r["ck"] for r in lines if r["ma"] in codes and "152" in (r["tk"] or ""))
    a, b = pick(hddt, mst, so, d) or other(hddt, so, d, value), pick(bk, mst, so, d) or other(bk, so, d, value)
    ref = a or b
    typo = None
    if a is None:
        typo = next(((so2, v) for (m2, so2), vals in hddt.items() if m2 == mst and so2 != so for v in vals
                     if v[0] and d and abs((v[0] - d).days) <= 5 and abs(v[1] - value) <= 1000), None)
        if typo:
            a = (typo[1][1], typo[1][0])
    if typo:
        why = f"Số hoặc ngày trên sổ khác HĐĐT: HĐĐT là số {typo[0]} ngày {typo[1][0]:%d/%m/%Y}, cùng số tiền"
    elif not so:
        why = "Không ghi số hóa đơn trên sổ mua hàng"
    elif ref is None:
        why = "Không thấy trên HĐĐT và bảng kê"
    elif a is None:
        why = "Chỉ có trên bảng kê, không có HĐĐT"
    elif abs(a[0] - value) > 1000:
        why = "Giá trị sổ khác HĐĐT"
    else:
        why = None
    first = min(r["ngay"] for r in lines)
    inv_day = a[1] if a else (ref[1] if ref else d)
    if inv_day and (inv_day - first).days > 0:
        why = (why + "; " if why else "") + "Ghi nhập trước ngày hóa đơn"
    elif inv_day and (first - inv_day).days > 31:
        why = (why + "; " if why else "") + "Ghi nhập sau ngày hóa đơn trên 31 ngày"
    t = tally[y]
    t["tong"][0] += 1
    t["tong"][1] += value
    for w in ("Số, ngày ghi khác HĐĐT" if typo and w.startswith("Số hoặc") else w for w in (why or "Khớp").split("; ")):
        t[w][0] += 1
        t[w][1] += value
    if why:
        invs.append([y, so or None, d, first, mst or None, lines[0]["ten"], ", ".join(sorted({r["ct"] for r in lines}))[:60], value, to_stock,
                     a[0] if a else None, b[0] if b else None, why])
order = ("Số hoặc ngày", "Không thấy trên HĐĐT và bảng kê", "Không ghi số", "Giá trị sổ", "Chỉ có trên bảng kê", "Ghi nhập")
invs.sort(key=lambda r: (r[0], next(i for i, o in enumerate(order) if r[11].startswith(o)), -r[7]))
for y in YEARS:
    print(y, "hoa don tren so mua:", {w: (n, f"{v:,.0f}") for w, (n, v) in tally[y].items()})
    print("   trong do vao kho, khong thay HD:", sum(1 for r in invs if r[0] == y and r[11].startswith("Không thấy") and r[8]),
          f"{sum(r[8] for r in invs if r[0] == y and r[11].startswith('Không thấy')):,.0f}")

# ---- C. đơn giá ----
price = defaultdict(list)
for r in pur:
    if r["ma"] in codes and r["sl"] > 0 and r["gt"] > 0:
        price[(r["nam"], r["ma"], r["dvt"])].append(r)
spread = []
for (y, ma, dvt), rows in price.items():
    unit = [(r["gt"] / r["sl"], r) for r in rows]
    lo, hi = min(unit, key=lambda u: u[0]), max(unit, key=lambda u: u[0])
    total = sum(r["gt"] for r in rows)
    if lo[0] > 0 and hi[0] / lo[0] >= 1.5 and total >= 20e6:
        spread.append([y, ma, rows[0]["hang"], dvt, len(rows), lo[0], lo[1]["ten"], hi[0], hi[1]["ten"], hi[0] / lo[0], total])
spread.sort(key=lambda r: (r[0], -r[10]))
print("mua khong qua kho:", {y: (sum(r["nam"] == y for r in direct), f"{sum(r['gt'] for r in direct if r['nam'] == y):,.0f}") for y in YEARS})
by = defaultdict(float)
for r in direct:
    by[(r["nam"], r["tk"])] += r["gt"]
print("   theo TK:", {key: f"{v:,.0f}" for key, v in by.items()})
print("don gia chenh >=1,5 lan (tong mua tu 20 trieu):", Counter(r[0] for r in spread))
for r in invs:
    if r[11].startswith(("Không thấy", "Giá trị")) and r[7] > 5e7:
        print("   ", r[0], r[1], r[2], str(r[5])[:44], f"so {r[7]:,.0f}", "HDDT", r[9], "BK", r[10], "|", r[11])
for x in sorted(items, key=lambda x: -abs(x["gt_kho"] - x["gt_mua"]))[:10]:
    print("   ", x["nam"], x["ma"], x["ten"][:36], f"kho {x['sl_kho']:,.1f}/{x['gt_kho']:,.0f}", f"mua {x['sl_mua']:,.1f}/{x['gt_mua']:,.0f}", x["why"])
for r in spread[:6]:
    print("    gia", r[0], r[1], r[2][:34], f"{r[5]:,.0f} -> {r[7]:,.0f}", f"x{r[9]:.1f}", f"tong {r[10]:,.0f}")
