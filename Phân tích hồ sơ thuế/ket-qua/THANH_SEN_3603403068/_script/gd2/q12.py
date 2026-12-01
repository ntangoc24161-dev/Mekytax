"""Q12: kiểm lại phát hiện điểm cao từ TỆP GỐC (không đọc sheet IN/KQ). Chỉ đọc."""
import datetime as dt
import re
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
import openpyxl
import xlrd
import build_books as m
import build_kq22 as k

RAW = m.b.RAW
Y = (2024, 2025)
tag = lambda e: e.tag.split("}")[-1]


def num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v or 0).replace(",", ""))
    except ValueError:
        return 0.0


def day(v):
    if isinstance(v, dt.datetime):
        return v.date()
    try:
        return dt.datetime.strptime(str(v).strip()[:10], "%d/%m/%Y").date()
    except ValueError:
        return None


dig = lambda v: re.sub(r"\D", "", str(v or ""))
thr = lambda d: 5e6 if d >= dt.date(2025, 7, 1) else 20e6
vn = lambda v: f"{v:,.0f}"

# ---- HĐĐT mua gốc ----
p = next((RAW / "1. DU LIEU THO NGANH THUE" / "1.2. Hoa don dien tu").glob("*MUAVAO*"))
rows = list(openpyxl.load_workbook(p, read_only=True, data_only=True).active.iter_rows(values_only=True))
h = rows[5]
inv, seen = [], defaultdict(int)
for r in rows[6:]:
    x = dict(zip(h, r))
    d = day(x.get("Ngày lập"))
    if not d or d.year not in Y:
        continue
    stt = str(x.get("Tình trạng HĐ") or "").lower()
    if stt in ("4", "6") or "đã bị thay thế" in stt or "đã bị hủy" in stt or "đã bị xóa" in stt:
        continue
    gt = num(x.get("Tiền chưa thuế")) or num(x.get("Tổng thanh toán"))
    inv.append(dict(d=d, mst=dig(x.get("MST người bán")), so=dig(x.get("Số hóa đơn")).lstrip("0"), gt=gt, thue=num(x.get("Tiền thuế GTGT")),
                    kh=x.get("Ký hiệu HĐ"), ten=x.get("Tên người bán"), stt=stt))
    seen[(x.get("Ký hiệu HĐ"), dig(x.get("Số hóa đơn")), dig(x.get("MST người bán")))] += 1
print("HDDT mua goc:", len(inv), "| khoa trung:", sum(v > 1 for v in seen.values()))

# ---- bảng kê mua gốc ----
bk = []
for p in (RAW / "2. HO SO NNT CUNG CAP" / "2.5. Bang ke mua vao ban ra").glob("Bang_ke*"):
    for s in xlrd.open_workbook(p).sheets():
        if "mua" not in s.name.lower() and "mau vào" not in s.name.lower():
            continue
        head = next(i for i in range(15) if "Số hóa đơn" in s.row_values(i))
        col = {str(c).strip(): j for j, c in enumerate(s.row_values(head)) if c != ""}
        pick = lambda *keys: next(j for n, j in col.items() if any(n.startswith(k_) for k_ in keys))
        js, jd, jm, jg, jt = pick("Số hóa đơn"), pick("Ngày hóa đơn"), pick("Mã số thuế"), pick("Giá trị HHDV", "Giá trị"), pick("Thuế GTGT")
        for i in range(head + 1, s.nrows):
            v = s.row_values(i)
            d = day(v[jd])
            if d and d.year in Y:
                bk.append(dict(d=d, so=dig(v[js]).lstrip("0"), mst=dig(v[jm]), gt=num(v[jg]), thue=num(v[jt])))
print("bang ke mua goc:", len(bk), "| GT", vn(sum(x["gt"] for x in bk)))


def clusters(src):
    g = defaultdict(list)
    for x in src:
        if x["mst"]:
            g[(x["d"], x["mst"])].append(x)
    out = [(key, v) for key, v in g.items() if len(v) >= 2 and sum(i["gt"] + i["thue"] for i in v) >= thr(key[0])]
    return len(out), sum(i["gt"] + i["thue"] for _, v in out for i in v)


for name, src in (("bang ke", bk), ("HDDT", inv)):
    n, v = clusters(src)
    print("TT01 tu", name, ":", n, "cum,", vn(v))

# ---- tờ khai GTGT: bản lần cao nhất mỗi quý ----
best = {}
for p in (RAW / "1. DU LIEU THO NGANH THUE" / "1.1. To khai XML").glob("*.xml"):
    root = ET.parse(p).getroot()
    leaf = {}
    for e in root.iter():
        if len(e) == 0:
            leaf.setdefault(tag(e), (e.text or "").strip())
    ky = leaf.get("kyKKhai", "")
    if "ct43" not in leaf or "ct23" not in leaf or not re.fullmatch(r"[1-4]/202[45]", ky):
        continue
    q, y = int(ky[0]), int(ky[2:])
    lan = int(leaf.get("soLan") or 0)
    if (y, q) not in best or lan > best[(y, q)][0]:
        best[(y, q)] = (lan, leaf, p.name)
print("to khai GTGT:", len(best), "quy | ban bo sung:", [f"Q{q}/{y} L{v[0]}" for (y, q), v in sorted(best.items()) if v[0]])
c43 = {key: num(v[1]["ct43"]) for key, v in best.items()}
print("GT15: so quy [43]>0 =", sum(v > 0 for v in c43.values()), "| [43] Q4/2025 =", vn(c43[(2025, 4)]), "| tong [42] =", vn(sum(num(v[1].get('ct42')) for v in best.values())))
hq = defaultdict(float)
for x in inv:
    hq[(x["d"].year, (x["d"].month - 1) // 3 + 1)] += x["gt"]
diff = {key: hq[key] - num(best[key][1]["ct23"]) for key in sorted(best)}
print("GT04: tong |HDDT - [23]| =", vn(sum(abs(v) for v in diff.values())), "|", {f"Q{q}/{y}": round(v) for (y, q), v in diff.items()})

# ---- HD04 top 5 ----
sup = defaultdict(float)
for x in inv:
    sup[x["mst"]] += x["gt"]
top = sorted(sup.values(), reverse=True)[:5]
print("HD04: top5", vn(sum(top)), f"ty le {sum(top) / sum(sup.values()):.4f}", "so NCC", len(sup), "tong", vn(sum(sup.values())))

# ---- sổ cái ----
so = {y: m.parse_so_cai(m.find_file(m.F21, y, "s03b"), y) for y in Y}
months = []
for y in Y:
    led = defaultdict(float)
    for a, v in so[y].items():
        if str(a) == "133":
            for t in v["txn"]:
                if not str(t["tkdu"]).startswith("333"):
                    led[t["gs"].month] += t["no"]
    for mo in range(1, 13):
        b_ = sum(x["thue"] for x in bk if x["d"].year == y and x["d"].month == mo)
        if abs(b_ - led[mo]) > 100:
            months.append(abs(b_ - led[mo]))
print("GT06:", len(months), "thang lech, tong tri tuyet doi", vn(sum(months)))

# ---- BCTC công ty 2025 ----
p = next((RAW / "2. HO SO NNT CUNG CAP" / "2.1. So ke toan tong hop va chi tiet").glob("2025_*BCTC*.xml"))
cd, kq = {}, {}
for s in ET.parse(p).getroot().iter():
    if tag(s) == "SoCuoiNam":
        for x in s:
            cd.setdefault(tag(x)[2:], num(x.text))
    if tag(s) == "NamNay":
        for x in s:
            if tag(x) in ("ct01", "ct10"):
                kq.setdefault(tag(x)[2:], num(x.text))
print("TN05: [140]", vn(cd.get("140", 0)), "+ [240]", vn(cd.get("240", 0)), "=", vn(cd.get("140", 0) + cd.get("240", 0)), "| DT", {a: vn(b) for a, b in kq.items()})

# ---- TNCN 05-2 năm 2024 ----
best5 = {}
for p in (RAW / "1. DU LIEU THO NGANH THUE" / "1.1. To khai XML").glob("*.xml"):
    root = ET.parse(p).getroot()
    leaf = {tag(e): (e.text or "").strip() for e in root.iter() if tag(e) in ("maTKhai", "kyKKhai", "soLan")}
    if leaf.get("maTKhai") == "953" and leaf.get("kyKKhai") == "2024":
        lan = int(leaf.get("soLan") or 0)
        if not best5 or lan > best5["lan"]:
            best5 = dict(lan=lan, root=root, file=p.name)
people = []
for pl in best5["root"].iter():
    if tag(pl) == "PLuc_05_2_BK_QTT":
        for e in pl.iter():
            if tag(e) == "BKeCTietCNhan":
                d = {tag(x): (x.text or "").strip() for x in e.iter() if len(x) == 0}
                if d.get("ct07"):
                    people.append(d)
no_tax = [d for d in people if not num(d.get("ct15")) and num(d.get("ct11")) > 0]
print("LD03:", best5["file"], "| 05-2", len(people), "nguoi | khong khau tru", len(no_tax), vn(sum(num(d.get("ct11")) for d in no_tax)),
      "| trong do tu 2 trieu tro len", sum(num(d.get("ct11")) >= 2e6 for d in no_tax))

# ---- KH02 ----
codes_tot = {}
import runpy, contextlib, io
with contextlib.redirect_stdout(io.StringIO()):
    nk = runpy.run_path(str(Path(__file__).with_name("nk.py")))
xnt = {y: m.parse_ton_kho(m.find_file(m.F22, y, "ton_kho"), y) for y in Y}
for y in Y:
    tot_in = xnt[y][1][3]
    buy = sum(r["gt"] - r["ck"] for r in nk["pur"] if r["nam"] == y and r["ma"] in nk["codes"])
    cts = {r["ct"] for r in nk["direct"] if r["nam"] == y}
    led = sum(t["no"] for a in ("621", "632", "241") if a in so[y] for t in so[y][a]["txn"] if t["ct"] in cts and not str(t["tkdu"]).startswith(("15", "9")))
    print("KH02", y, ": mua ma vat tu", vn(buy), "- nhap kho (dong tong bao cao)", vn(tot_in), "=", vn(buy - tot_in), "| No 621/632/241 cua cac chung tu do", vn(led))

# ---- TN18 từ sổ quỹ gốc ----
vou = defaultdict(lambda: dict(tk=set(), amt=0.0, dg=""))
for p in sorted((RAW / "2. HO SO NNT CUNG CAP" / "2.1. So ke toan tong hop va chi tiet").glob("*quy_tien_mat*")):
    s_ = xlrd.open_workbook(p).sheet_by_index(0)
    head = next(i for i in range(15) if "Số phiếu chi" in s_.row_values(i))
    col = {str(c).strip(): j for j, c in enumerate(s_.row_values(head)) if c != ""}
    co = col["Số phát sinh"] + 1
    while s_.cell_value(head + 1, co) != "Có":
        co += 1
    for i in range(head + 2, s_.nrows):
        v = s_.row_values(i)
        d = day(v[col["Ngày hạch toán"]])
        so_phieu, amt = str(v[col["Số phiếu chi"]]).strip(), num(v[co])
        if not d or not amt:
            continue
        e = vou[(d, so_phieu)]
        e["amt"] += amt
        e["tk"].add(str(v[col["TK đối ứng"]]).split(".")[0])
        e["dg"] = v[col["Diễn giải"]]
buy = [(key, e) for key, e in vou.items() if e["amt"] >= thr(key[0]) and any(t.startswith(("15", "133", "621", "622", "623", "627", "641", "642", "811", "242", "241", "211")) for t in e["tk"])]
print("TN18: phieu chi mua hang dat nguong", len(buy), vn(sum(e["amt"] for _, e in buy)))
