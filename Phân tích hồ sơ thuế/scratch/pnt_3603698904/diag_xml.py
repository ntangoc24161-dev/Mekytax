# -*- coding: utf-8 -*-
"""Diag: parse XML + 4-sheet + CVC for PNT 3603698904."""
from __future__ import annotations
import json, sys
from collections import Counter, defaultdict
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_v3 as b

print("ROOT", b.ROOT.exists(), b.ROOT)
print("SHEET4", b.SHEET4.exists(), b.SHEET4.name)

print("XML parse...")
tks, skipped = b.parse_all_xml()
print(" parsed", len(tks), "skipped", len(skipped))
print(" skip sample", skipped[:12])
c = Counter((t.loai, t.nam) for t in tks)
print(" by loai/nam")
for k, n in sorted(c.items()):
    print(" ", k, n)
print(" gtgt ky", sorted({t.ky for t in tks if t.loai == "gtgt"}))
print(" tndn ky", sorted({(t.nam, t.ky, t.loai_tkhai, t.so_lan) for t in tks if t.loai == "tndn"}))
print(" bctc ky", sorted({(t.nam, t.ky, t.loai_tkhai, t.so_lan) for t in tks if t.loai == "bctc"}))
print(" tncn ky", sorted({(t.nam, t.ky, t.loai_tkhai) for t in tks if t.loai == "tncn"}))

# sample ct
for t in sorted([x for x in tks if x.loai == "gtgt" and x.nam == 2025], key=lambda x: x.ky):
    ct = t.chi_tieu
    print(" GTGT", t.ky, t.loai_tkhai, t.so_lan, "ct22", ct.get("22"), "ct23", ct.get("23"), "ct24", ct.get("24"), "ct34", ct.get("34"), "ct35", ct.get("35"), "ct40", ct.get("40"), "file", Path(t.file).name[:60])

print("4-sheet...")
in01, in02 = b.load_4sheet()
print(" hddt", len(in01), "bk", len(in02))
from collections import defaultdict as dd
h = dd(lambda: [0, 0.0])
for r in in01:
    if r["Tinh_vao_tong"] != "Có":
        continue
    h[(r["Chieu"], r["Nam"])][0] += 1
    h[(r["Chieu"], r["Nam"])][1] += r["GT_chua_thue"] or 0
print(" HDDT by chieu/nam")
for k in sorted(h):
    print(" ", k, h[k][0], round(h[k][1]))
k2 = dd(lambda: [0, 0.0])
for r in in02:
    k2[(r["Chieu"], r["Nam"])][0] += 1
    k2[(r["Chieu"], r["Nam"])][1] += r["GT_chua_thue"] or 0
print(" BK by chieu/nam")
for k in sorted(k2):
    print(" ", k, k2[k][0], round(k2[k][1]))

print("CVC...")
try:
    f0, f1 = b.load_f0_f1()
    print(" F0", len(f0), "NNT in F0", b.MST in f0 or b.MST[:10] in f0, "F1 nnt", len(f1.get(b.MST, [])))
except Exception as e:
    print(" CVC err", type(e), e)
try:
    ca = b.load_ca_set()
    print(" CA", len(ca), "NNT in CA", b.MST in ca or b.MST[:10] in ca)
except Exception as e:
    print(" CA err", type(e), e)

out = Path(__file__).with_name("diag_xml.json")
out.write_text(json.dumps({
    "n_tk": len(tks),
    "n_skip": len(skipped),
    "skip": skipped[:40],
    "gtgt": [(t.ky, t.loai_tkhai, t.so_lan, Path(t.file).name) for t in tks if t.loai=="gtgt"],
    "tndn": [(t.nam, t.ky, t.loai_tkhai, t.so_lan, Path(t.file).name) for t in tks if t.loai=="tndn"],
    "bctc": [(t.nam, t.ky, t.loai_tkhai, Path(t.file).name) for t in tks if t.loai=="bctc"],
}, ensure_ascii=False, indent=2), encoding="utf-8")
print("wrote", out)
