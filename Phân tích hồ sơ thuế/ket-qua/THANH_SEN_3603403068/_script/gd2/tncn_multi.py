"""Bóc tra cứu thu nhập đa nguồn (thư mục 3.3) và đối chiếu định danh với phụ lục 05 của công ty."""
import json
import re
import unicodedata
from collections import defaultdict
from pathlib import Path
import openpyxl
import build_gd1 as b
import tncn_data

SCR = Path(__file__).parent
SRC = b.RAW / "3. DU LIEU BO SUNG & TRA CUU QLT" / "3.3. Tra cuu TNCN da nguon & Nhan su"
NNT = "3603403068"
COL = dict(mst=1, ten=2, nguon=3, mst_ct=6, ten_ct=7, cqt_ct=9, nop02=17, uyquyen=20, tnct=21, giam_tru_row=25, bh=27, thue_kt=29,
           tong_tnct=33, giam_tru=34, tn_tinh_thue=35, thue_ps=36, con_pn=38, nop_thua=40, cccd=41)


def num(v):
    try:
        return float(str(v).strip() or 0)
    except ValueError:
        return 0.0


def s(v):
    return "" if v is None else str(v).strip()


def fold(name):
    t = unicodedata.normalize("NFD", name.lower().replace("đ", "d"))
    return re.sub(r"\s+", " ", "".join(c for c in t if unicodedata.category(c) != "Mn")).strip()


def collect():
    people = {}
    for y in (2024, 2025):
        f = next(p for p in SRC.iterdir() if p.name.lower() == f"{y}.xlsx")
        ws = openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        h = [s(x) for x in rows[0]]
        assert h[COL["mst"]] == "MST cá nhân" and h[COL["mst_ct"]] == "MST CQ chi trả" and h[COL["cccd"]] == "Số CCCD" \
            and h[COL["tnct"]].startswith("Tổng Thu nhập chịu thuế") and h[COL["con_pn"]].startswith("Số thuế còn PN"), h
        for r in rows[1:]:
            if not s(r[COL["mst"]]):
                continue
            key = (y, s(r[COL["mst"]]))
            p = people.setdefault(key, dict(nam=y, mst=s(r[COL["mst"]]), ten=s(r[COL["ten"]]), cccd=s(r[COL["cccd"]]), rows=[]))
            p["rows"].append(dict(mst_ct=s(r[COL["mst_ct"]]), ten_ct=s(r[COL["ten_ct"]]), cqt=s(r[COL["cqt_ct"]]), nguon=s(r[COL["nguon"]]),
                                  tnct=num(r[COL["tnct"]]), bh=num(r[COL["bh"]]), thue=num(r[COL["thue_kt"]]), tong=num(r[COL["tong_tnct"]]),
                                  giam=num(r[COL["giam_tru"]]), con_pn=num(r[COL["con_pn"]]), nop_thua=num(r[COL["nop_thua"]]),
                                  ps=num(r[COL["thue_ps"]]), uq=s(r[COL["uyquyen"]]), nop02=s(r[COL["nop02"]])))
    out = []
    for key, p in people.items():
        mine = [x for x in p["rows"] if x["mst_ct"].replace("-", "") == NNT]
        other = [x for x in p["rows"] if x["mst_ct"].replace("-", "") != NNT]
        out.append(dict(p, tai_nnt=sum(x["tnct"] for x in mine), noi_khac=sum(x["tnct"] for x in other),
                        ct_khac=list(dict.fromkeys(x["ten_ct"] for x in other)), mst_khac=list(dict.fromkeys(x["mst_ct"] for x in other)),
                        cqt_khac=list(dict.fromkeys(x["cqt"] for x in other)), bh=sum(x["bh"] for x in p["rows"]),
                        thue=sum(x["thue"] for x in p["rows"]), tong=p["rows"][0]["tong"], giam=p["rows"][0]["giam"],
                        con_pn=p["rows"][0]["con_pn"], nop_thua=p["rows"][0]["nop_thua"], so_noi=len({x["mst_ct"] for x in p["rows"]})))
    return out


def identity_check(lookup):
    """So họ tên - CCCD - MST giữa phụ lục 05 công ty nộp và dữ liệu tra cứu của cơ quan thuế."""
    xml = tncn_data.collect()
    issues = []
    for y in (2024, 2025):
        look = [p for p in lookup if p["nam"] == y]
        by_cccd, by_mst, by_name = defaultdict(list), defaultdict(list), defaultdict(list)
        for p in look:
            by_cccd[p["cccd"]].append(p)
            by_mst[p["mst"]].append(p)
            by_name[fold(p["ten"])].append(p)
        for x in xml[y]["a"] + xml[y]["c"]:
            name = fold(x["ten"])
            c = by_cccd.get(x["cccd"], [])
            m = by_mst.get(x["mst"], []) if x["mst"] else []
            nm = by_name.get(name, [])
            base = dict(nam=y, bk=x["bk"], ten=x["ten"], mst=x["mst"], cccd=x["cccd"], tnct=x["tnct"])
            if c and all(fold(p["ten"]) != name for p in c):
                issues.append(dict(base, loai="CCCD đứng tên người khác", tra_cuu=f"{c[0]['ten']} (MST {c[0]['mst']})"))
            elif m and all(fold(p["ten"]) != name for p in m):
                issues.append(dict(base, loai="MST đứng tên người khác", tra_cuu=f"{m[0]['ten']} (CCCD {m[0]['cccd']})"))
            elif not c and not m and nm:
                issues.append(dict(base, loai="Cùng tên, khác CCCD", tra_cuu=f"{nm[0]['ten']} (CCCD {nm[0]['cccd']}, MST {nm[0]['mst']})"))
            elif not c and not m and not nm:
                issues.append(dict(base, loai="Không có trong tra cứu", tra_cuu=""))
    return issues, xml


if __name__ == "__main__":
    lookup = collect()
    issues, xml = identity_check(lookup)
    for y in (2024, 2025):
        l = [p for p in lookup if p["nam"] == y]
        bad = [p for p in l if abs(sum(x["tnct"] for x in p["rows"]) - p["tong"]) > 1]
        print(y, "tra cuu:", len(l), "nguoi | quyet toan cong ty:", len(xml[y]["a"] + xml[y]["c"]), "| co noi khac:", sum(p["noi_khac"] > 0 for p in l),
              "| con phai nop >0:", sum(p["con_pn"] > 0 for p in l), f"{sum(p['con_pn'] for p in l):,.0f}",
              "| TNCT tai NNT:", f"{sum(p['tai_nnt'] for p in l):,.0f}", "| lech tong theo dong:", len(bad))
    print("van de dinh danh:", len(issues))
    for i in issues:
        print(f"  {i['nam']} {i['loai']:28s} QT: {i['ten']:24s} CCCD {i['cccd']} MST {i['mst']:11s} {i['tnct']:>13,.0f} | tra cuu: {i['tra_cuu']}")
    (SCR / "multi.json").write_text(json.dumps(dict(lookup=lookup, issues=issues), ensure_ascii=False), encoding="utf-8")
