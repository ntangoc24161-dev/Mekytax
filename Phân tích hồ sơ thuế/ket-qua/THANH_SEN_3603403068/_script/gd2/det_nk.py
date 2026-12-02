import sys
from pathlib import Path
exec(compile(Path("nk.py").read_text(encoding="utf-8"), "nk", "exec"))
print("--- chi tiet")
for r in invs:
    if r[11].startswith(("Chỉ có", "Không")) and r[7] > 1e6 or ("trước" in r[11] and r[7] > 1e8):
        inv_day = r[2]
        print(r[0], r[1], "ngayHD", r[2], "ghi", r[3], str(r[5])[:40], f"{r[7]:,.0f}", r[6][:30], r[11])
for r in pur:
    if so_(r["so"]) == "3955":
        print("   DHD", r["ct"], r["tk"], r["ma"], r["hang"][:40], r["sl"], f"{r['gt']:,.0f}")
from collections import defaultdict
v = defaultdict(float)
for r in direct:
    v[(r["ten"][:40], r["tk"])] += r["gt"]
for key, val in sorted(v.items(), key=lambda kv: -kv[1])[:6]:
    print("  truc tiep", key, f"{val:,.0f}")
