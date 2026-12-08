# -*- coding: utf-8 -*-
"""Parse BCTC XML 2020-2025: SoCuoiNam/SoDauNam, KQKD, LCTT khau hao."""
from __future__ import annotations

import glob
import hashlib
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(
    0,
    r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\thu-muc-mau-ho-so-doanh-nghiep",
)
from dien_bang_tinh import ban_hieu_luc, doc_xml, first, ln, num, txt  # noqa: E402

XML_DIR = Path(
    r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
    r"\1. KIEM TRA TAI TRU SO NNT\2026\Dang kiem tra\KE HOACH"
    r"\THANH_THANH_PHUONG_3600840461\1. DU LIEU THO NGANH THUE\1.1. To khai XML"
)
MST = "3600840461"


def ct_block(el):
    out = {}
    if el is None:
        return out
    for c in el:
        n = ln(c.tag)
        if n.startswith("ct") and (c.text or "").strip():
            v = num(txt(c))
            if v is not None:
                out[n[2:]] = v
    return out


def parse_bctc(path: Path):
    root = ET.parse(path).getroot()
    rec = doc_xml(path)
    if not rec or rec["kind"] != "bctc":
        return None
    rec["cuoi"] = ct_block(first(root, "SoCuoiNam"))
    rec["dau"] = ct_block(first(root, "SoDauNam"))
    kq = first(root, "PL_KQHDSXKD")
    rec["kq_nn"] = ct_block(first(kq, "NamNay") if kq is not None else None)
    rec["kq_nt"] = ct_block(first(kq, "NamTruoc") if kq is not None else None)
    lctt = first(root, "PL_LCTTTT") or first(root, "PL_LCTTGT") or first(root, "LCTT")
    rec["lctt_nn"] = ct_block(first(lctt, "NamNay") if lctt is not None else None)
    rec["lctt_tags"] = []
    if lctt is not None:
        rec["lctt_tags"] = sorted({ln(x.tag) for x in lctt.iter()})[:40]
    rec["path"] = path
    return rec


def main():
    seen, recs = set(), []
    for f in sorted(glob.glob(str(XML_DIR / "BCTC*.xml"))):
        p = Path(f)
        h = hashlib.sha256(p.read_bytes()).hexdigest()
        if h in seen:
            continue
        seen.add(h)
        r = parse_bctc(p)
        if r and (not r["mst"] or r["mst"].startswith(MST)):
            recs.append(r)
    best = ban_hieu_luc(recs, lambda r: r["nam"])
    print("years", sorted(best))
    keys = ["110", "111", "130", "131", "132", "136", "140", "141", "150", "152",
            "153", "220", "222", "223", "270", "300", "310", "311", "312", "317",
            "320", "400", "411", "421", "440"]
    kq_keys = ["21", "22", "23", "30", "50"]
    for y in sorted(best):
        r = best[y]
        print(f"\n==== {y} {r['file']} loai={r['loai']} lan={r['so_lan']}")
        print("  cuoi", {k: r["cuoi"].get(k) for k in keys})
        print("  dau ", {k: r["dau"].get(k) for k in keys})
        print("  kq  ", {k: r["kq_nn"].get(k) for k in kq_keys})
        print("  lctt tags", r["lctt_tags"])
        print("  lctt", r["lctt_nn"])
        hm_c = r["cuoi"].get("223")
        hm_d = r["dau"].get("223")
        if hm_c is not None and hm_d is not None:
            print("  delta HM 223 (dau-cuoi)", hm_d - hm_c)


if __name__ == "__main__":
    main()
