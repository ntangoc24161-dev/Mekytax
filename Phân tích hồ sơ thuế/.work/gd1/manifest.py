import os, hashlib, json, datetime
from collections import Counter

ROOT = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH\PHUC_NGUYEN_TIEN_3603698904-chua so"
LROOT = "\\\\?\\" + ROOT  # long-path prefix for Windows

out = []
for dp, dn, fn in os.walk(LROOT):
    for f in fn:
        p = os.path.join(dp, f)
        rel = os.path.relpath(p, LROOT)
        top = rel.split(os.sep)[0]
        st = os.stat(p)
        h = hashlib.sha256()
        with open(p, "rb") as fh:
            for chunk in iter(lambda: fh.read(1 << 20), b""):
                h.update(chunk)
        out.append({
            "rel": rel,
            "top": top,
            "size": st.st_size,
            "mtime": datetime.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d"),
            "sha256": h.hexdigest(),
        })

here = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(here, "manifest.json"), "w", encoding="utf-8") as fh:
    json.dump(out, fh, ensure_ascii=False, indent=1)
print(len(out), "files")
print(Counter(x["top"] for x in out))
