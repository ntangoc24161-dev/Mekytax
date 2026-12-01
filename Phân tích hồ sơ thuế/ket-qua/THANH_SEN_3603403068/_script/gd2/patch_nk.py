from pathlib import Path
p = Path("nk.py")
s = p.read_text(encoding="utf-8")

def sub(a, b):
    global s
    assert a in s, a[:60]
    s = s.replace(a, b, 1)

# --- tài khoản ghi Nợ của từng chứng từ
sub("# ---- A. theo mã hàng ----", '''so_cai = {y: k.m.parse_so_cai(k.m.find_file(F, y, "s03b"), y) for y in YEARS}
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

# ---- A. theo mã hàng ----''')
sub('    if r["ma"] in codes:\n        e = buy', '    if r["ma"] in codes and "152" in (r["tk"] or ""):\n        e = buy')
sub('bsl, bgt = (b["sl"] - b["sl_tra"], b["gt"] - b["gt_tra"] - b["ck"]) if b else (0, 0)', 'bsl, bgt = (b["sl"], b["gt"] - b["ck"]) if b else (0, 0)')
sub('''        use = same or ([v for v in cand if v[0] and d and v[0].year == d.year])
    return''' if False else '''    use = same or ([v for v in cand if v[0] and d and v[0].year == d.year])
    return''', '''    use = same or ([v for v in cand if v[0] and d and v[0].year == d.year])
    return''')
sub("invs, tally = [], defaultdict", '''def other(src, so, d, value):
    """Cùng số và ngày nhưng MST ghi khác trên sổ, hoặc cùng ngày và cùng tiền."""
    for (mst_, so2), vals in src.items():
        same = [v for v in vals if v[0] == d]
        if same and abs(sum(v[1] for v in same) - value) <= 1000:
            return sum(v[1] for v in same), d
    return None


invs, tally = [], defaultdict''')
sub("    a, b = pick(hddt, mst, so, d), pick(bk, mst, so, d)\n", "    a, b = pick(hddt, mst, so, d) or other(hddt, so, d, value), pick(bk, mst, so, d) or other(bk, so, d, value)\n")
sub('r["ct"].startswith(("NK", "MH")))\n    a, b', '"152" in (r["tk"] or ""))\n    a, b')
sub('if r["ma"] in codes and r["sl"] > 0 and r["gt"] > 0 and r["ct"].startswith(("NK", "MH")):', 'if r["ma"] in codes and r["sl"] > 0 and r["gt"] > 0:')
sub('print("don gia chenh', '''print("mua khong qua kho:", {y: (sum(r["nam"] == y for r in direct), f"{sum(r['gt'] for r in direct if r['nam'] == y):,.0f}") for y in YEARS})
by = defaultdict(float)
for r in direct:
    by[(r["nam"], r["tk"])] += r["gt"]
print("   theo TK:", {key: f"{v:,.0f}" for key, v in by.items()})
print("don gia chenh''')
p.write_text(s, encoding="utf-8")
print("ok")
