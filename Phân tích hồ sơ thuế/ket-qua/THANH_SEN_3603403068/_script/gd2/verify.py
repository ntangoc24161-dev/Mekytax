"""Kiểm độc lập 10 phát hiện điểm cao từ file gốc (chỉ đọc). Không dùng bảng trung gian KQ1/KQ2."""
import datetime as dt
import re
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
import openpyxl
import xlrd

RAW = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THANH_SEN_3603403068")


def rows(p):
    if p.suffix.lower() == ".xls":
        for sh in xlrd.open_workbook(str(p)).sheets():
            yield sh.name, [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
    else:
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        for ws in wb.worksheets:
            yield ws.title, [["" if v is None else v for v in r] for r in ws.iter_rows(values_only=True)]


def n(v):
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "")
    if not s:
        return 0.0
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    for f in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(str(v).strip()[:10], f).date()
        except ValueError:
            pass
    return None


def dig(v):
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    d = re.sub(r"\D", "", s)
    return "0" + d if len(d) in (9, 12) else d


def num_so(v):
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return re.sub(r"\D", "", s).lstrip("0")


def q(d):
    return (d.year, (d.month - 1) // 3 + 1)


def vn(v):
    return f"{v:,.0f}".replace(",", ".")


# ---------- hóa đơn điện tử ----------
def portal(kind):
    f = next(p for p in RAW.rglob("HDDT_*.xlsx") if ("MUAVAO" in p.name) == (kind == "mua") and "1.2." in str(p))
    inv = {}
    statuses = Counter()
    for _, data in rows(f):
        for r in data:
            if len(r) < 21 or date(r[4]) is None or not str(r[2]).strip():
                continue
            mst = dig(r[5] if kind == "mua" else r[8])
            key = (mst, str(r[2]).strip(), num_so(r[3]))
            x = inv.setdefault(key, dict(mst=mst, kh=str(r[2]).strip(), so=num_so(r[3]), ngay=date(r[4]), ten=str(r[6] if kind == "mua" else r[9]),
                                         gt=0.0, thue=0.0, tt=str(r[20]).strip(), mh="", lines=0))
            x["gt"] += n(r[15])
            x["thue"] += n(r[17])
            x["mh"] += " " + str(r[11])
            x["lines"] += 1
            statuses[x["tt"]] += 1
    return list(inv.values()), statuses


# ---------- bảng kê ----------
def bang_ke():
    out = {"mua": [], "ban": []}
    totals = []
    for p in sorted(RAW.rglob("*")):
        if "2.5." not in str(p) or not p.name.lower().startswith("bang_ke"):
            continue
        for sheet, data in rows(p):
            t = sheet.lower()
            kind = "ban" if "bán" in t and "vào" not in t else "mua"
            hdr = None
            for r in data:
                cells = [str(x).strip() for x in r]
                if hdr is None:
                    if any(c.startswith("Số hóa đơn") for c in cells):
                        idx = lambda *s: next((i for i, c in enumerate(cells) if c.startswith(s)), None)
                        hdr = (idx("Số hóa đơn"), idx("Ngày hóa đơn"), idx("Mã số thuế"), idx("Doanh số", "Giá trị HHDV"), idx("Thuế GTGT"), idx("Tên"))
                    continue
                first = cells[0]
                if first.startswith("Tổng cộng"):
                    totals.append((sheet, n(r[hdr[3]]), n(r[hdr[4]])))
                    continue
                d = date(r[hdr[1]])
                if d is None or first.startswith(("Cộng", "Nhóm")):
                    continue
                out[kind].append(dict(so=num_so(r[hdr[0]]), ngay=d, mst=dig(r[hdr[2]]), gt=n(r[hdr[3]]), thue=n(r[hdr[4]]), ten=str(r[hdr[5]])))
    return out, totals


def returns():
    best = {}
    for p in RAW.rglob("*.xml"):
        if not p.relative_to(RAW).parts[0].startswith("1."):
            continue
        root = ET.parse(p).getroot()
        tag = lambda e: e.tag.split("}")[-1]
        info = {tag(e): (e.text or "").strip() for e in root.iter() if tag(e) in ("maTKhai", "kyKKhai", "soLan")}
        if info.get("maTKhai") not in ("842", "01/GTGT") and "GTGT" not in p.name.upper():
            continue
        m = re.fullmatch(r"([1-4])/(\d{4})", info.get("kyKKhai", ""))
        if not m or m.group(2) not in ("2024", "2025"):
            continue
        vals = {tag(e): n(e.text) for e in root.iter() if tag(e) in ("ct23", "ct24", "ct25", "ct34", "ct35")}
        if "ct23" not in vals:
            continue
        key, lan = (int(m.group(2)), int(m.group(1))), int(info.get("soLan") or 0)
        if key not in best or lan > best[key][0]:
            best[key] = (lan, vals)
    return {k: v[1] for k, v in best.items()}


def main():
    mua, st_m = portal("mua")
    ban, st_b = portal("ban")
    bk, bk_tot = bang_ke()
    tk = returns()
    in_year = lambda x: x["ngay"].year in (2024, 2025)
    print("== NGUON GOC")
    print("HDDT mua:", len(mua), "hoa don | tinh trang (dong):", dict(st_m))
    print("HDDT ban:", len(ban), "| tinh trang:", dict(st_b))
    print("Bang ke mua", len(bk["mua"]), "gt", vn(sum(x["gt"] for x in bk["mua"])), "| ban", len(bk["ban"]), "| dong tong nguon:", [(s, vn(a)) for s, a, _ in bk_tot])
    print("To khai GTGT hieu luc:", len(tk))

    good = lambda x: x["tt"] in ("Hóa đơn mới", "1")
    key = lambda x: (x["mst"], x["so"])
    all_by = defaultdict(list)
    for x in mua:
        all_by[key(x)].append(x)
    bk_by = defaultdict(list)
    for x in bk["mua"]:
        bk_by[key(x)].append(x)

    # ---------- GT07 ----------
    print("\n== GT07: dong bang ke mua vao khong co tren HDDT")
    amt_idx = defaultdict(list)
    for x in mua:
        amt_idx[(x["mst"], round(x["gt"]))].append(x)
        amt_idx[("so", x["so"], round(x["gt"]))].append(x)
    cat = defaultdict(list)
    for x in bk["mua"]:
        hits = all_by.get(key(x), [])
        if any(good(h) for h in hits):
            continue
        if hits:
            c = "co tren HDDT nhung khac tinh trang 'moi'"
        elif amt_idx.get((x["mst"], round(x["gt"]))):
            c = "cung MST va so tien, khac so HD"
        elif x["so"] and amt_idx.get(("so", x["so"], round(x["gt"]))):
            c = "cung so HD va so tien, khac MST"
        elif any(h["mst"][:10] == x["mst"][:10] and h["so"] == x["so"] for h in mua):
            c = "khac duoi chi nhanh MST"
        elif not x["so"]:
            c = "bang ke khong co so HD"
        else:
            c = "khong tim thay"
        cat[c].append(x)
    for c, lst in sorted(cat.items(), key=lambda kv: -sum(abs(v["gt"]) for v in kv[1])):
        print(f"  {c}: {len(lst)} dong, {vn(sum(abs(v['gt']) for v in lst))}")
    nf = sorted(cat.get("khong tim thay", []), key=lambda v: -abs(v["gt"]))
    for v in nf[:8]:
        print("     ", v["ngay"], v["so"], v["mst"], v["ten"][:36], vn(v["gt"]), "thue", vn(v["thue"]))
    print("  trong 'khong tim thay': dong thue = 0:", sum(1 for v in nf if not v["thue"]), "| gt cua dong thue 0:", vn(sum(v["gt"] for v in nf if not v["thue"])))

    # ---------- GT04 ----------
    print("\n== GT04: gia tri mua vao to khai [23] so HDDT (theo ngay HD)")
    tot_abs = 0
    for (y, qq), v in sorted(tk.items()):
        h = sum(x["gt"] for x in mua if q(x["ngay"]) == (y, qq) and good(x))
        b = sum(x["gt"] for x in bk["mua"] if q(x["ngay"]) == (y, qq))
        diff = h - v["ct23"]
        tot_abs += abs(diff)
        only_h = sum(x["gt"] for x in mua if q(x["ngay"]) == (y, qq) and good(x) and key(x) not in bk_by)
        later = sum(x["gt"] for x in mua if q(x["ngay"]) == (y, qq) and good(x) and key(x) in bk_by
                    and all(q(z["ngay"]) != (y, qq) for z in bk_by[key(x)]))
        print(f"  Q{qq}/{y}: [23] {vn(v['ct23'])} | HDDT {vn(h)} | BK {vn(b)} | HDDT-TK {vn(diff)} | HDDT khong len BK {vn(only_h)}")
    print("  tong tri tuyet doi HDDT-[23]:", vn(tot_abs))
    h_all = sum(x["gt"] for x in mua if in_year(x) and good(x))
    print("  ca ky: HDDT", vn(h_all), "| [23]", vn(sum(v["ct23"] for v in tk.values())), "| chenh", vn(h_all - sum(v["ct23"] for v in tk.values())))

    # ---------- DQ07 ----------
    print("\n== DQ07: dong bang ke tro toi HD khong phai 'Hoa don moi'")
    total = same = 0
    for kind, port, lst in (("mua", mua, bk["mua"]), ("ban", ban, bk["ban"])):
        idx = defaultdict(list)
        for x in port:
            idx[(x["mst"], x["so"])].append(x)
        for z in lst:
            hits = idx.get((z["mst"], z["so"]), [])
            if hits and not any(good(h) for h in hits):
                total += abs(z["gt"])
                eq = any(abs(h["gt"] - z["gt"]) < 2 for h in hits)
                same += abs(z["gt"]) if eq else 0
                print("  ", kind, z["ngay"], z["so"], z["mst"], "BK", vn(z["gt"]), "| HDDT", [(vn(h["gt"]), h["tt"][:28]) for h in hits])
    print("  tong |BK|:", vn(total), "| trong do so tien trung HD bi loai:", vn(same))

    # ---------- TT01 ----------
    print("\n== TT01: cum >=2 HD cung ngay cung NCC (bang ke), tong thanh toan >= nguong")
    cl = defaultdict(list)
    for x in bk["mua"]:
        cl[(x["ngay"], x["mst"])].append(x)
    th = lambda d: 5e6 if d >= dt.date(2025, 7, 1) else 2e7
    res = [(k, v) for k, v in cl.items() if len(v) >= 2 and sum(i["gt"] + i["thue"] for i in v) >= th(k[0])]
    split = [(k, v) for k, v in res if all(i["gt"] + i["thue"] < th(k[0]) for i in v)]
    print("  cum:", len(res), "tong", vn(sum(i["gt"] + i["thue"] for _, v in res for i in v)),
          "| cum ma TUNG HD deu duoi nguong (dung nghia chia nho):", len(split), vn(sum(i["gt"] + i["thue"] for _, v in split for i in v)))
    bymst = Counter()
    for (d, m), v in res:
        bymst[(m, v[0]["ten"][:40])] += sum(i["gt"] + i["thue"] for i in v)
    for (m, t), v in bymst.most_common(4):
        print("     ", m, t, vn(v))

    # ---------- TN18 ----------
    print("\n== TN18: chi tien mat (so quy goc) co TK doi ung mua hang/thue, tong phieu >= nguong")
    g = defaultdict(lambda: dict(amt=0.0, tk=set(), dg=""))
    for p in RAW.rglob("*So_ke_toan_chi_tiet_quy_tien_mat*"):
        for _, data in rows(p):
            for r in data:
                d = date(r[0]) if r else None
                if d and str(r[5]).strip() == "1111" and n(r[9]) > 0:
                    x = g[(date(r[1]) or d, str(r[3]).strip())]
                    x["amt"] += n(r[9])
                    x["tk"].add(str(r[7]).strip())
                    x["dg"] = x["dg"] or str(r[4])
    buy = [(k, v) for k, v in g.items() if v["amt"] >= th(k[0]) and any(t.startswith(("152", "153", "156", "133")) for t in v["tk"])]
    pure = [(k, v) for k, v in buy if all(t.startswith(("152", "153", "156", "133")) for t in v["tk"])]
    print("  phieu:", len(buy), vn(sum(v["amt"] for _, v in buy)), "| chi gom hang va thue:", len(pure), vn(sum(v["amt"] for _, v in pure)))
    inv_amounts = defaultdict(list)
    for x in mua:
        inv_amounts[round(x["gt"] + x["thue"])].append(x)
    matched = 0
    for (d, so), v in sorted(buy, key=lambda kv: -kv[1]["amt"]):
        m = [x for a in range(round(v["amt"]) - 2, round(v["amt"]) + 3) for x in inv_amounts.get(a, []) if abs((x["ngay"] - d).days) <= 45]
        matched += bool(m)
        print("   ", d, so, vn(v["amt"]), sorted(v["tk"]), "| HD khop tien:", [(x["so"], str(x["ngay"]), x["ten"][:22]) for x in m[:1]], "|", v["dg"][:60])
    print("  phieu tim duoc HDDT cung so tien (+-45 ngay):", matched, "/", len(buy))

    # ---------- HD01, HD03 ----------
    print("\n== HD01/HD03")
    targets = {"0100110768024": "F0 (cot ban sheet F1)", "3600630513": "cong an", "3601035228": "cong an", "3603674068": "cong an", "0102737963018": "cong an"}
    total_all = sum(x["gt"] for x in mua if in_year(x) and good(x))
    only_bk = sum(x["gt"] for x in bk["mua"] if key(x) not in all_by)
    hit = 0
    for m, lab in targets.items():
        a = [x for x in mua if x["mst"] == m and in_year(x) and good(x)]
        b = [x for x in bk["mua"] if x["mst"] == m]
        extra = [x for x in b if key(x) not in all_by]
        v = sum(x["gt"] for x in a) + sum(x["gt"] for x in extra)
        hit += v
        print(f"   {m} {lab}: HDDT {len(a)} HD {vn(sum(x['gt'] for x in a))} | bang ke {len(b)} dong {vn(sum(x['gt'] for x in b))} | cong (HDDT + chi BK) {vn(v)}")
    print("  tong 5 NCC", vn(hit), "| mau so (HDDT moi + chi BK)", vn(total_all + only_bk), "| ty trong", f"{hit / (total_all + only_bk):.2%}",
          "| chi theo bang ke:", f"{sum(x['gt'] for x in bk['mua'] if x['mst'] in targets) / sum(x['gt'] for x in bk['mua']):.2%}")


if __name__ == "__main__":
    main()
