"""Rà việc ghép đối tượng trên bảng tổng hợp công nợ với hóa đơn điện tử (không ghi file)."""
import re
from pathlib import Path

src = (Path(__file__).parent / "cn.py").read_text(encoding="utf-8")
head = src[:src.index("# ---- người bán trả lại tiền")]
head = head[:head.index("with open(KQ22")] + head[head.index("def summary("):]
exec(compile(head, "cn_head", "exec"))


def tokens(s):
    s = str(s or "").upper()
    s = re.sub(r"CÔNG TY|TNHH|TRÁCH NHIỆM HỮU HẠN|MỘT THÀNH VIÊN|MTV|CỔ PHẦN|\bCP\b|THƯƠNG MẠI|DỊCH VỤ|\bTM\b|\bDV\b|CHI NHÁNH|VIỆT NAM|CO\.LTD", " ", s)
    return set(re.findall(r"\w+", s))


for acct, chieu in (("131", "BAN"), ("331", "MUA")):
    seen = {}
    for y in YEARS:
        for x in debt[(y, acct)][0]:
            seen.setdefault((x["ma"], x["ten"]), []).append((y, x["so"]))
    print(f"\n######## {acct}: {len(seen)} doi tuong")
    used = set()
    for (ma, ten), ys in seen.items():
        hit = match(dict(ma=ma, ten=ten), chieu)
        code = re.sub(r"\D", "", ma)
        for e in hit:
            used.add(e["mst"])
        if hit:
            how = "MST" if any(e["mst"] == code for e in hit) else "ten" if any(norm(e["ten"]) == norm(ten) for e in hit) else "duoi MST"
            if how == "duoi MST" or len(hit) > 1:
                print("  [kiem]", how, ma, ten[:55], "->", [(e["mst"], e["ten"][:55]) for e in hit])
    free = [e for e in inv[chieu].values() if e["mst"] not in used]
    print("  -- khong ghep duoc:")
    for (ma, ten), ys in seen.items():
        if match(dict(ma=ma, ten=ten), chieu):
            continue
        t = tokens(ten)
        cand = sorted(((len(t & tokens(e["ten"])) / max(1, len(t | tokens(e["ten"]))), e) for e in free), key=lambda p: -p[0])[:2]
        code = re.sub(r"\D", "", ma)
        bycode = [e for e in inv[chieu].values() if len(code) >= 4 and code in e["mst"]]
        print("  ", ma, "|", ten[:60], "|", [(y, f"{max(so[2], so[3]):,.0f}") for y, so in ys])
        for score, e in cand:
            if score >= 0.25:
                print("        ten gan:", f"{score:.2f}", e["mst"], e["ten"][:60], {k_: round(v) for k_, v in e["y"].items()})
        for e in bycode:
            print("        ma nam trong MST:", e["mst"], e["ten"][:60], {k_: round(v) for k_, v in e["y"].items()})
    print("  -- HDDT khong co doi tuong tren cong no (tren 50 trieu):")
    for e in sorted(free, key=lambda e: -sum(e["y"].values()))[:25]:
        if sum(e["y"].values()) > 5e7:
            print("     ", e["mst"], e["ten"][:60], {k_: round(v) for k_, v in e["y"].items()})
