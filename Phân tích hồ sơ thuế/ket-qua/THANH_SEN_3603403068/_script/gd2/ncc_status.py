"""Ghép trạng thái đăng ký thuế (danh bạ NNT) với nhà cung cấp mua vào 2024-2025."""
import datetime as dt
import re
from collections import Counter, defaultdict
import build_kq22 as k
import build_kq21 as g
import match_risk as mr
import danhba

ACTIVE = "NNT đang hoạt động"


def dig(v):
    return (mr.msts(v) or [re.sub(r"\D", "", str(v))])[0]


def so_(v):
    return re.sub(r"\D", "", str(v or "")).lstrip("0")


def day(v):
    try:
        return dt.datetime.strptime(str(v)[:10], "%d/%m/%Y").date()
    except ValueError:
        return None


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return day(v)


def suppliers():
    """Mỗi hóa đơn một lần: ghép bảng kê với HĐĐT theo số+MST, rồi cùng ngày+tiền."""
    mua = g.invoices(k.K11, "IN01_HDDT", "MUA")
    bk = g.invoices(k.K12, "IN02_BangKe", "MUA")
    used = [False] * len(bk)
    by_key, by_amt = defaultdict(list), defaultdict(list)
    for i, x in enumerate(bk):
        by_key[(so_(x["So_HD"]), dig(x["MST_chuan"]))].append(i)
        by_amt[(str(x["Ngay_HD"])[:10], round(float(x["GT_chua_thue"] or 0)))].append(i)
    lines, pending = [], []
    for x in mua:
        line = dict(mst=dig(x["MST_DoiTac_chuan"]), ten=x["Ten_NB"], so=str(x["So_HD"]), ngay=to_date(x["Ngay_HD"]),
                    gt=float(x["GT_chua_thue"] or 0), thue=float(x["Thue_GTGT"] or 0), nam=int(x["Nam"]))
        hit = [i for i in by_key.get((so_(x["So_HD"]), line["mst"]), []) if not used[i]]
        for i in hit:
            used[i] = True
        if not hit:
            pending.append(line)
        lines.append(line)
    for line in pending:
        for i in by_amt.get((str(line["ngay"])[:10], round(line["gt"])), []):
            if not used[i] and (dig(bk[i]["MST_chuan"]) == line["mst"] or so_(bk[i]["So_HD"]) == so_(line["so"])):
                used[i] = True
                break
    # số hóa đơn ghi nhầm: cùng MST, cùng tiền, ngày lệch tối đa 5 ngày
    paired = {(so_(x["So_HD"]), dig(x["MST_chuan"])) for i, x in enumerate(bk) if used[i]}
    free = [line for line in lines if (so_(line["so"]), line["mst"]) not in paired]
    for i, x in enumerate(bk):
        if used[i]:
            continue
        for line in free:
            d_ = to_date(x["Ngay_HD"])
            if (line["mst"] == dig(x["MST_chuan"]) and abs(line["gt"] - float(x["GT_chua_thue"] or 0)) <= 1000
                    and float(x["GT_chua_thue"] or 0) > 1000 and d_ and line["ngay"] and abs((d_ - line["ngay"]).days) <= 5):
                used[i] = True
                free.remove(line)
                break
    for i, x in enumerate(bk):
        if not used[i]:
            lines.append(dict(mst=dig(x["MST_chuan"]), ten=x["Ten_DoiTac"], so=str(x["So_HD"] or ""), ngay=to_date(x["Ngay_HD"]),
                              gt=float(x["GT_chua_thue"] or 0), thue=float(x["Thue_GTGT"] or 0), nam=int(x["Nam"])))
    sup = {}
    for x in lines:
        s = sup.setdefault(x["mst"], dict(mst=x["mst"], ten=x["ten"], lines=[]))
        s["ten"] = s["ten"] or x["ten"]
        s["lines"].append(x)
    return sup


def directory():
    out, conflicts = {}, set()
    for _, rows in danhba.sheets():
        head = rows[1]
        col = {v: k_ for k_, v in head.items()}
        need = ("Mã số thuế", "Tên người nộp thuế", "Trạng thái ĐKT tổ chức", "Trạng thái ĐKT cá nhân", "Ngày đóng trạng thái tổ chức",
                "Tạm nghỉ từ ngày", "Tạm nghỉ đến ngày", "Lý do đóng MST tổ chức")
        assert all(n in col for n in need), [n for n in need if n not in col]
        for r in rows[2:]:
            mst = dig(r.get(col["Mã số thuế"], ""))
            if not mst:
                continue
            rec = dict(ten=r.get(col["Tên người nộp thuế"], ""),
                       status=r.get(col["Trạng thái ĐKT tổ chức"]) or r.get(col["Trạng thái ĐKT cá nhân"]) or "",
                       dong=r.get(col["Ngày đóng trạng thái tổ chức"], ""), tu=r.get(col["Tạm nghỉ từ ngày"], ""),
                       den=r.get(col["Tạm nghỉ đến ngày"], ""), lydo=r.get(col["Lý do đóng MST tổ chức"], ""))
            if mst in out and out[mst]["status"] != rec["status"]:
                conflicts.add(mst)
            out.setdefault(mst, rec)
    return out, conflicts


def compute():
    sup = suppliers()
    book, conflicts = directory()
    for s in sup.values():
        rec = book.get(s["mst"])
        s["status"] = rec["status"] if rec else None
        s["rec"] = rec
        s["n"] = len(s["lines"])
        for y in (2024, 2025):
            s[f"y{y}"] = sum(x["gt"] for x in s["lines"] if x["nam"] == y)
        s["gt"] = s["y2024"] + s["y2025"]
        s["thue"] = sum(x["thue"] for x in s["lines"])
        eff = None
        if rec:
            eff = day(rec["tu"]) if "tạm ngừng" in rec["status"].lower() else day(rec["dong"])
        s["eff"] = eff
        after = [x for x in s["lines"] if eff and x["ngay"] and x["ngay"] >= eff]
        s["n_after"], s["gt_after"] = len(after), sum(x["gt"] for x in after)
    return sup, book, conflicts


def is_excluded(status):
    return status == ACTIVE or status.startswith("NNT ngừng hoạt động và đã hoàn thành thủ tục")


if __name__ == "__main__":
    sup, book, conflicts = compute()
    print("danh ba MST:", len(book), "| MST co hai trang thai:", len(conflicts), "| NCC:", len(sup))
    c = Counter(s["status"] for s in sup.values())
    for st, n in c.most_common():
        l = [s for s in sup.values() if s["status"] == st]
        print(f"  {n:3d} | {st or '(khong co trong danh ba)'} | mua {sum(s['gt'] for s in l):,.0f} | thue {sum(s['thue'] for s in l):,.0f}"
              f" | HD sau ngay doi trang thai {sum(s['n_after'] for s in l)} ({sum(s['gt_after'] for s in l):,.0f})")
    for s in sup.values():
        if s["status"] and s["status"] != ACTIVE:
            print("   ", s["status"][:45], s["mst"], str(s["ten"])[:40], f"{s['gt']:,.0f}", "| ngay", s["eff"], "| sau:", s["n_after"], f"{s['gt_after']:,.0f}")
