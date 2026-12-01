from pathlib import Path
p = Path("q12.py"); s = p.read_text(encoding="utf-8")
a = s.index("        for i in range(s.nrows):\n            v = s.row_values(i)\n            d = day(v[1])")
z = s.index('print("bang ke mua goc:"')
s = s[:a] + '''        head = next(i for i in range(15) if "Số hóa đơn" in s.row_values(i))
        col = {str(c).strip(): j for j, c in enumerate(s.row_values(head)) if c != ""}
        pick = lambda *keys: next(j for n, j in col.items() if any(n.startswith(k_) for k_ in keys))
        js, jd, jm, jg, jt = pick("Số hóa đơn"), pick("Ngày hóa đơn"), pick("Mã số thuế"), pick("Giá trị HHDV", "Giá trị"), pick("Thuế GTGT")
        for i in range(head + 1, s.nrows):
            v = s.row_values(i)
            d = day(v[jd])
            if d and d.year in Y:
                bk.append(dict(d=d, so=dig(v[js]).lstrip("0"), mst=dig(v[jm]), gt=num(v[jg]), thue=num(v[jt])))
''' + s[z:]
a = s.index("# ---- TN18 từ sổ quỹ gốc ----")
s = s[:a] + '''# ---- TN18 từ sổ quỹ gốc ----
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
'''
p.write_text(s, encoding="utf-8")
