"""Bóc quyết toán TNCN (05/QTT) và phụ lục 05-1, 05-2 của bản nộp sau cùng mỗi năm, thư mục cơ quan thuế."""
import json
from pathlib import Path
from xml.etree import ElementTree as ET
import build_gd1 as b

SCR = Path(__file__).parent


def tag(e):
    return e.tag.split("}")[-1]


def num(v):
    try:
        return float(v or 0)
    except ValueError:
        return 0.0


def rows_of(root, name):
    out = []
    for pl in root.iter():
        if tag(pl) == name:
            for e in pl.iter():
                if tag(e) == "BKeCTietCNhan":
                    d = {tag(x): (x.text or "").strip() for x in e.iter() if len(x) == 0}
                    if d.get("ct07"):
                        out.append(d)
    return out


def totals_of(root, name):
    out = {}
    for pl in root.iter():
        if tag(pl) == name:
            stack = [c for c in pl if tag(c) != "BKeCTietCNhan"]
            while stack:
                e = stack.pop()
                if tag(e) == "BKeCTietCNhan":
                    continue
                if len(e):
                    stack += list(e)
                elif tag(e).startswith("ct"):
                    out[tag(e)] = num(e.text)
    return out


def collect():
    best = {}
    for p in b.RAW.rglob("*.xml"):
        if not p.relative_to(b.RAW).parts[0].startswith("1."):
            continue
        root = ET.parse(p).getroot()
        info = {tag(e): (e.text or "").strip() for e in root.iter() if tag(e) in ("maTKhai", "kyKKhai", "soLan")}
        if info.get("maTKhai") != "953" or info.get("kyKKhai") not in ("2023", "2024", "2025"):
            continue
        y, lan = int(info["kyKKhai"]), int(info.get("soLan") or 0)
        if y not in best or lan > best[y][0]:
            best[y] = (lan, p, root)
    out = {}
    for y, (lan, p, root) in sorted(best.items()):
        main = next(e for e in root.iter() if tag(e) == "CTieuTKhaiChinh")
        m = {tag(x): num(x.text) for x in main.iter() if len(x) == 0 and tag(x).startswith("ct")}
        a = [dict(ten=d["ct07"], mst=d.get("ct08", ""), cccd=d.get("ct09", ""), tnct=num(d.get("ct12")), phu_thuoc=num(d.get("ct16")),
                  giam_tru=num(d.get("ct17")), bh=num(d.get("ct19")), thue=num(d.get("ct22")), bk="05-1") for d in rows_of(root, "PLuc_05_1_BK_QTT")]
        c = [dict(ten=d["ct07"], mst=d.get("ct08", ""), cccd=d.get("ct09", ""), tnct=num(d.get("ct11")), thue=num(d.get("ct15")),
                  bh=0.0, bk="05-2", raw=d) for d in rows_of(root, "PLuc_05_2_BK_QTT")]
        out[y] = dict(lan=lan, file=p.name, main=m, a=a, c=c, ta=totals_of(root, "PLuc_05_1_BK_QTT"), tc=totals_of(root, "PLuc_05_2_BK_QTT"))
    return out


if __name__ == "__main__":
    data = collect()
    (SCR / "tncn.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    keys = set()
    for y, d in data.items():
        a, c = d["a"], d["c"]
        print(y, "ban", d["lan"], "| ct16", d["main"].get("ct16"), "ct23", f"{d['main'].get('ct23', 0):,.0f}")
        print("   05-1:", len(a), "TNCT", f"{sum(x['tnct'] for x in a):,.0f}", "bh", f"{sum(x['bh'] for x in a):,.0f}", "thue(ct22)", f"{sum(x['thue'] for x in a):,.0f}",
              "| tong PL ct28,ct33,ct35,ct38:", [f"{d['ta'].get(t, 0):,.0f}" for t in ("ct28", "ct33", "ct35", "ct38")])
        print("   05-2:", len(c), "TNCT", f"{sum(x['tnct'] for x in c):,.0f}", "thue", f"{sum(x['thue'] for x in c):,.0f}", "| tong PL:", {k: v for k, v in d["tc"].items() if v})
        if c:
            print("   05-2 mau:", {k: v for k, v in c[0]["raw"].items() if v not in ("", "0")})
        print("   thue main:", {k: v for k, v in d["main"].items() if v and k >= "ct28"})
        if y >= 2024:
            keys |= {x["cccd"] or x["mst"] or x["ten"] for x in a + c}
        ids = [x["cccd"] for x in a + c if x["cccd"]]
        print("   CCCD trung trong nam:", len(ids) - len(set(ids)))
    print("so nguoi khac nhau 2024-2025:", len(keys))
