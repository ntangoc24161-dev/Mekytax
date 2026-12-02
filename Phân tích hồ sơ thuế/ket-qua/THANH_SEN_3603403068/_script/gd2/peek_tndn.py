import re, sys
from xml.etree import ElementTree as ET
import build_gd1 as b
for p in sorted(b.RAW.rglob("*.xml")):
    s = p.name.upper()
    if not ("TNDN" in s) or not ("2024" in str(p) or "2025" in str(p)):
        continue
    root = ET.parse(p).getroot()
    tag = lambda e: e.tag.split("}")[-1]
    info = {tag(e): (e.text or "").strip() for e in root.iter() if tag(e) in ("kyKKhai", "loaiTKhai", "soLan", "ngayKy", "maTKhai", "ngayLapTKhai")}
    print("=====", p.relative_to(b.RAW).parts[0][:20], p.name[-60:], info)
    for e in root.iter():
        if "03-1A" in tag(e) or "03_1A" in tag(e) or "03-1A" in str(e.attrib):
            leaves = [(tag(x), x.text) for x in e.iter() if len(x) == 0 and x.text and x.text.strip() not in ("0", "")]
            print("  PL", tag(e), leaves[:14])
            break
