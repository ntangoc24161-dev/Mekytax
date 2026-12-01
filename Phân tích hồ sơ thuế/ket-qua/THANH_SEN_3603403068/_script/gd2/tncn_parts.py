"""Tính ba bảng bổ sung: sai thông tin định danh, chưa thấy trong tra cứu, rủi ro không bảo hiểm / không khấu trừ."""
import json
import re
from collections import defaultdict
from pathlib import Path
import tncn_data
import tncn_multi as tm
from tncn_multi import fold

SCR = Path(__file__).parent


def mst_ok(m):
    """Kiểm số kiểm tra của MST 10 số."""
    if not re.fullmatch(r"\d{10}", m):
        return None
    s = sum(int(d) * w for d, w in zip(m[:9], (31, 29, 23, 19, 17, 13, 7, 5, 3)))
    return (10 - s % 11) == int(m[9])


def people():
    xml = tncn_data.collect()
    out = []
    for y, d in sorted(xml.items()):
        for x in d["a"] + d["c"]:
            out.append(dict(x, nam=y, mst=x["mst"].strip(), cccd=x["cccd"].strip()))
    return out


def compute():
    rows = people()
    lookup = tm.collect()
    by_year = defaultdict(list)
    for p in lookup:
        by_year[p["nam"]].append(p)
    # lịch sử tên theo CCCD và MST qua các năm quyết toán của công ty (2023-2025)
    names_cccd, names_mst, ids_name = defaultdict(dict), defaultdict(dict), defaultdict(dict)
    for x in rows:
        if x["cccd"]:
            names_cccd[x["cccd"]][x["nam"]] = x["ten"]
        if x["mst"]:
            names_mst[x["mst"]][x["nam"]] = x["ten"]
        ids_name[fold(x["ten"])][x["nam"]] = x["cccd"]

    wrong, missing, risk = [], [], []
    for x in rows:
        y = x["nam"]
        if y not in (2024, 2025):
            continue
        look = by_year[y]
        name = fold(x["ten"])
        same = next((p for p in look if fold(p["ten"]) == name and (p["cccd"] == x["cccd"] or p["mst"] == x["mst"])), None)
        c = next((p for p in look if x["cccd"] and p["cccd"] == x["cccd"]), None)
        m = next((p for p in look if x["mst"] and p["mst"] == x["mst"]), None)
        nm = next((p for p in look if fold(p["ten"]) == name), None)
        errs = []
        if c and fold(c["ten"]) != name:
            errs.append(f"CCCD đứng tên {c['ten']} (MST {c['mst']}) theo tra cứu")
        if m and fold(m["ten"]) != name:
            errs.append(f"MST đứng tên {m['ten']} theo tra cứu")
        if same:
            if x["mst"] and x["mst"] != same["mst"] and x["mst"] != x["cccd"]:
                errs.append(f"MST trên quyết toán khác MST tra cứu ({same['mst']})")
            if x["cccd"] and same["cccd"] and x["cccd"] != same["cccd"]:
                errs.append(f"CCCD trên quyết toán khác CCCD tra cứu ({same['cccd']})")
        ok = mst_ok(x["mst"])
        if ok is False and x["mst"] != x["cccd"]:
            errs.append("MST sai số kiểm tra")
        hist_c = {v for v in names_cccd.get(x["cccd"], {}).values()}
        if len({fold(v) for v in hist_c}) > 1:
            errs.append("Cùng CCCD khai tên khác nhau qua các năm: " + "; ".join(f"{yy} {v}" for yy, v in sorted(names_cccd[x["cccd"]].items())))
        hist_m = {v for v in names_mst.get(x["mst"], {}).values()}
        if x["mst"] and x["mst"] != x["cccd"] and len({fold(v) for v in hist_m}) > 1:
            errs.append("Cùng MST khai tên khác nhau qua các năm: " + "; ".join(f"{yy} {v}" for yy, v in sorted(names_mst[x["mst"]].items())))
        if errs:
            wrong.append(dict(x, errs=errs, ref=same or c or m or nm))
        if not same:
            why = []
            if not x["mst"]:
                why.append("quyết toán không ghi MST")
            if m is None:
                why.append("MST trên quyết toán không có trong tra cứu" if x["mst"] else "")
            if nm is None:
                why.append("không có tên trong tra cứu")
            if c is not None and fold(c["ten"]) != name:
                why.append(f"CCCD thuộc {c['ten']}")
            missing.append(dict(x, why="; ".join(w for w in why if w) or "không khớp đồng thời tên và định danh"))
        flag = (x["bk"] == "05-1" and not x["bh"]) or (x["bk"] == "05-2" and not x["thue"])
        if flag:
            ref = same or c
            other = ref["noi_khac"] if ref else None
            risk.append(dict(x, other=other, total=ref["tong"] if ref else None,
                             kind="05-1 không có bảo hiểm được trừ" if x["bk"] == "05-1" else "05-2 không khấu trừ thuế TNCN",
                             matched=same is not None))
    n_mst = sum(1 for p in lookup if mst_ok(p["mst"]) is False)
    return dict(wrong=wrong, missing=missing, risk=risk, rows=[r for r in rows if r["nam"] in (2024, 2025)], lookup_bad_check=n_mst,
                lookup_n=len(lookup))


if __name__ == "__main__":
    d = compute()
    print("lao dong 2024-2025:", len(d["rows"]), "| MST tra cuu sai so kiem tra:", d["lookup_bad_check"], "/", d["lookup_n"],
          "| MST quyet toan rong:", sum(not r["mst"] for r in d["rows"]), "| MST = CCCD:", sum(r["mst"] == r["cccd"] for r in d["rows"]))
    print("BANG A sai thong tin:", len(d["wrong"]))
    for w in d["wrong"]:
        print("  ", w["nam"], w["bk"], w["ten"], w["mst"], w["cccd"], "->", " / ".join(w["errs"]))
    print("BANG B chua thay trong tra cuu:", len(d["missing"]))
    for w in d["missing"]:
        print("  ", w["nam"], w["bk"], w["ten"], w["mst"], w["cccd"], "|", w["why"])
    for kind in ("05-1", "05-2"):
        l = [r for r in d["risk"] if r["bk"] == kind]
        for y in (2024, 2025):
            s = [r for r in l if r["nam"] == y]
            print(f"BANG C {kind} {y}: {len(s)} nguoi, TNCT {sum(r['tnct'] for r in s):,.0f}, co thu nhap noi khac {sum(1 for r in s if r['other'])}")
