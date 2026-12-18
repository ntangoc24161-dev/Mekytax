import glob, re, os
import xml.etree.ElementTree as ET
B = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\1. DU LIEU THO NGANH THUE\1.1. To khai XML"
keys = ["ct22","ct23","ct24","ct24a","ct25","ct28","ct29","ct31","ct32","ct33","ct34","ct35","ct36","ct37","ct38","ct39","ct40","ct40a","ct40b","ct41","ct42","ct43"]
for f in sorted(glob.glob(os.path.join(B,"*.xml"))):
    n = os.path.basename(f)
    if "GTGT" not in n.upper(): continue
    try: root = ET.parse(f).getroot()
    except Exception as e:
        print(n, "LOI", e); continue
    vals = {}
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if tag in keys and el.text and el.text.strip():
            vals[tag] = el.text.strip()
    ky = ""
    for el in root.iter():
        t = el.tag.split("}")[-1]
        if t in ("kyKKhai","KyKKhai","kyKeKhai") and el.text: ky = el.text.strip(); break
    print(f"{n[:55]:57} ky={ky:10} " + "  ".join(f"{k}={vals[k]}" for k in keys if k in vals))
