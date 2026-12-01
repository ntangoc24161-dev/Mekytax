"""Tính số liệu cho KQ3 từ KQ1/KQ2 v2, sổ nguồn, BCTC và risk.json. Chỉ đọc."""
import datetime as dt
import json
import re
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
import openpyxl
import build_kq22 as k
import build_kq21 as g
import build_books as m
import hd_match
import match_risk as mr
import redo_ncc as rn
import tncn_data
import ncc_status
import tncn_multi
import tncn_parts

SCR = Path(__file__).parent
YEARS = (2024, 2025)
NNT = "3603403068"


def f(v):
    return float(v or 0)


def vn(v):
    return f"{v:,.0f}".replace(",", ".")


def pc(v):
    return f"{v * 100:.2f}%".replace(".", ",")


def tag(e):
    return e.tag.split("}")[-1]


def bctc(top, pat):
    fs = [p for p in m.b.RAW.rglob("*.xml") if p.relative_to(m.b.RAW).parts[0].startswith(top) and pat in p.name]
    assert len(fs) == 1, (top, pat, fs)
    root = ET.parse(fs[0]).getroot()
    cd, kq = defaultdict(float), defaultdict(float)
    for s in root.iter():
        if tag(s) == "SoCuoiNam":
            for x in s:
                cd[tag(x)[2:]] = f(x.text)
        if tag(s) == "PL_KQHDSXKD":
            for part in s:
                if tag(part) == "NamNay":
                    for x in part:
                        kq[tag(x)[2:]] = f(x.text)
    return cd, kq, fs[0].name


def collect():
    d = {}
    d["bs"], d["pl"], d["bctc_file"] = {}, {}, {}
    for y, top, pat in ((2024, "1.", "BCTC 11320260415655721"), (2025, "2.", "BCTC-01012025")):
        d["bs"][y], d["pl"][y], d["bctc_file"][y] = bctc(top, pat)
    d["tk"] = g.effective_returns()
    d["all_tk"] = [x for x in k.load(k.K11, "IN03_ToKhai_GTGT") if str(x["Nam"]) in ("2024", "2025")]
    d["tndn"] = g.tndn_revenue()
    inv = {c: g.invoices(k.K11, "IN01_HDDT", c) for c in ("MUA", "BAN")}
    bk = {c: g.invoices(k.K12, "IN02_BangKe", c) for c in ("MUA", "BAN")}
    d["inv"], d["bk"] = inv, bk
    d["all01"] = [x for x in k.load(k.K11, "IN01_HDDT") if str(x["Nam"]) in ("2024", "2025")]
    d["all02"] = k.load(k.K12, "IN02_BangKe")
    d["so_cai"] = {y: m.parse_so_cai(m.find_file(m.F21, y, "s03b"), y) for y in YEARS}

    def key(x, so, mst):
        return (re.sub(r"\D", "", str(x[so])).lstrip("0"), re.sub(r"\D", "", str(x[mst])))

    a, b = defaultdict(list), defaultdict(list)
    for x in inv["MUA"]:
        a[key(x, "So_HD", "MST_DoiTac_chuan")].append(x)
    for x in bk["MUA"]:
        b[key(x, "So_HD", "MST_chuan")].append(x)
    rest_bk = [x for kk, v in b.items() if kk not in a for x in v]
    rest_hd = [x for kk, v in a.items() if kk not in b for x in v]
    used = set()
    d["only_bk"] = []
    for x in rest_bk:
        hit = None
        for i, h in enumerate(rest_hd):
            if i not in used and str(h["Ngay_HD"])[:10] == str(x["Ngay_HD"])[:10] and abs(f(h["GT_chua_thue"]) - f(x["GT_chua_thue"])) < 2:
                ka, kb = key(h, "So_HD", "MST_DoiTac_chuan"), key(x, "So_HD", "MST_chuan")
                if ka[0] == kb[0] or ka[1] == kb[1]:
                    hit = i
                    break
        if hit is None:
            d["only_bk"].append(x)
        else:
            used.add(hit)
    # số hóa đơn ghi nhầm: cùng MST, cùng tiền, ngày lệch tối đa 5 ngày
    d["renum"], left = [], []
    for x in d["only_bk"]:
        kb, vx, dx = key(x, "So_HD", "MST_chuan"), f(x["GT_chua_thue"]), ncc_status.to_date(x["Ngay_HD"])
        hit = None
        for i, h in enumerate(rest_hd):
            dh = ncc_status.to_date(h["Ngay_HD"])
            if (i not in used and vx > 1000 and key(h, "So_HD", "MST_DoiTac_chuan")[1] == kb[1] and abs(f(h["GT_chua_thue"]) - vx) <= 1000
                    and dx and dh and abs((dx - dh).days) <= 5):
                hit = i
                break
        if hit is None:
            left.append(x)
        else:
            used.add(hit)
            d["renum"].append((x, rest_hd[hit]))
    d["only_bk"] = left
    d["only_hd"] = [h for i, h in enumerate(rest_hd) if i not in used]
    d["fuzzy"] = len(used)
    mism = []
    for kk in set(a) & set(b):
        va, vb = sum(f(x["GT_chua_thue"]) for x in a[kk]), sum(f(x["GT_chua_thue"]) for x in b[kk])
        if abs(va - vb) > 1000:
            mism.append((kk, a[kk][0]["Ten_NB"], va, vb))
    d["mism"] = mism
    excl = {key(x, "So_HD", "MST_DoiTac_chuan"): x for x in d["all01"]
            if not str(x["Tinh_vao_tong"]).startswith("Có")}
    d["excl_in_bk"] = [(x, excl[key(x, "So_HD", "MST_chuan")]) for x in d["all02"]
                       if key(x, "So_HD", "MST_chuan") in excl]
    dup = defaultdict(list)
    for x in d["all02"]:
        dup[(x["Chieu"], str(x["So_HD"]), str(x["MST_chuan"]), str(x["Ngay_HD"]), f(x["GT_chua_thue"]))].append(x)
    d["dup"] = [v for v in dup.values() if len(v) > 1]
    d["bad_mst"] = [x for x in d["all02"] if len(re.sub(r"\D", "", str(x["MST_chuan"] or ""))) not in (10, 13)]
    d["no_sym"] = [x for x in d["all02"] if not x["Ky_hieu_HD"]]

    # NCC: danh sách mua vào CHỈ so sheet F0 (cán bộ chốt); công ty đang xét so F0, F1, công an
    by_sup, names = defaultdict(float), {}
    for x in inv["MUA"]:
        m_ = (rn.mr.msts(x["MST_DoiTac_chuan"]) or [str(x["MST_DoiTac_chuan"])])[0]
        by_sup[m_] += f(x["GT_chua_thue"])
        names[m_] = x["Ten_NB"]
    for x in d["only_bk"]:
        m_ = (rn.mr.msts(x["MST_chuan"]) or [str(x["MST_chuan"])])[0]
        by_sup[m_] += f(x["GT_chua_thue"])
        names.setdefault(m_, x["Ten_DoiTac"])
    rec = rn.match(set(by_sup) | {NNT})
    d["sup"] = sorted((dict(mst=m_, ten=names[m_], group="F0", total=v, cv="; ".join(x["cv"] for x in rec[m_] if x["role"] == "F0"))
                       for m_, v in by_sup.items() if any(x["role"] == "F0" for x in rec.get(m_, []))), key=lambda r: -r["total"])
    d["n_sup"] = len(by_sup)
    d["nnt_records"] = len(rec.get(NNT, []))
    d["risk_dates"] = json.loads((SCR / "risk.json").read_text(encoding="utf-8"))["modified"]
    d["mua_total"] = sum(f(x["GT_chua_thue"]) for x in inv["MUA"])
    d["ncc_total"] = sum(by_sup.values())
    top = sorted(by_sup.items(), key=lambda kv: -kv[1])[:5]
    d["top5"] = [(m_, names[m_], v) for m_, v in top]
    d["top5_ratio"] = sum(v for _, v in top) / d["ncc_total"]
    d["multi"] = tncn_multi.collect()
    d["id_issues"], _ = tncn_multi.identity_check(d["multi"])
    d["parts"] = tncn_parts.compute()
    d["tncn"] = tncn_data.collect()
    d["status"] = ncc_status.compute()[0]

    # tiền mặt và cụm hóa đơn
    ws = openpyxl.load_workbook(k.DST, read_only=False, data_only=False)["KQ2_Cong_no_Tien_mat"]
    cash, clusters, sec = [], [], "a"
    for r in range(34, ws.max_row + 1):
        if str(ws[f"A{r}"].value or "").startswith("3b"):
            sec = "b"
            continue
        if sec == "a" and isinstance(ws[f"D{r}"].value, (int, float)):
            cash.append(dict(so=ws[f"A{r}"].value, ngay=ws[f"B{r}"].value, tk=ws[f"C{r}"].value, tien=ws[f"D{r}"].value,
                             nd=ws[f"E{r}"].value, doi=ws[f"F{r}"].value, nhom=ws[f"G{r}"].value))
        if sec == "b" and isinstance(ws[f"F{r}"].value, (int, float)):
            clusters.append(dict(ngay=ws[f"B{r}"].value, mst=ws[f"C{r}"].value, ten=ws[f"D{r}"].value, n=ws[f"E{r}"].value,
                                 gt=ws[f"F{r}"].value, thue=ws[f"G{r}"].value))
    d["cash"], d["clusters"] = cash, clusters
    d["cash_buy"] = [c for c in cash if "Mua hàng" in c["nhom"] or "Thuế GTGT" in c["nhom"]]

    # kho
    d["stock"] = {}
    for y in YEARS:
        items, tot_ = m.parse_ton_kho(m.find_file(m.F22, y, "ton_kho"), y)
        d["stock"][y] = dict(tot=tot_, neg=[i for i in items if i["nums"][6] < -0.001 or i["nums"][7] < -1])
    d["contracts"], d["dt511"], d["gv632"] = hd_match.build()

    # công nợ: số dư gộp, tiền trả lại hai chiều
    d["refund_kh"] = [x for x in k.load(k.K12, "IN10_Chi_tien_mat") if str(x["TK_doi_ung"]).startswith("131")]
    d["refund_ncc"] = [t for y in YEARS for t in d["so_cai"][y]["331"]["txn"] if t["co"] and str(t["tkdu"]).startswith("11")]
    # nhập kho so sổ mua hàng và hóa đơn
    import contextlib, io, runpy
    with contextlib.redirect_stdout(io.StringIO()):
        nk = runpy.run_path(str(SCR / "nk.py"))
    d["nk"] = {n: nk[n] for n in ("pur", "direct", "invs", "items", "stock", "codes")}
    return d


if __name__ == "__main__":
    d = collect()
    print("only_bk", len(d["only_bk"]), "only_hd", len(d["only_hd"]), "mism", len(d["mism"]), "excl_in_bk", len(d["excl_in_bk"]),
          "dup", len(d["dup"]), "bad_mst", len(d["bad_mst"]), "no_sym", len(d["no_sym"]))
    print("sup F0", [(s["mst"], vn(s["total"])) for s in d["sup"]])
    print("top5", pc(d["top5_ratio"]), "cash", len(d["cash"]), "buy", len(d["cash_buy"]), vn(sum(c["tien"] for c in d["cash_buy"])),
          "clusters", len(d["clusters"]), "neg stock", [len(d["stock"][y]["neg"]) for y in YEARS])
    for x, e in d["excl_in_bk"][:12]:
        print("  excl in BK:", x["Chieu"], x["So_HD"], str(x["Ten_DoiTac"])[:30], vn(f(x["GT_chua_thue"])), vn(f(x["Thue_GTGT"])), "TT", e["Trang_thai_HD"])
    for x in d["inv"]["BAN"] + [y for y in d["all01"] if y["Chieu"] == "BAN" and not str(y["Tinh_vao_tong"]).startswith("Có")]:
        if int(x["Nam"]) == 2024 and x["Thang"] and int(x["Quy"]) == 3 or (not str(x["Tinh_vao_tong"]).startswith("Có")):
            print("  BAN", x["Nam"], x["Ky_hieu_HD"], x["So_HD"], vn(f(x["GT_chua_thue"])), x["Thue_suat"], vn(f(x["Thue_GTGT"])), x["Trang_thai_HD"], str(x["Tinh_vao_tong"])[:30])
