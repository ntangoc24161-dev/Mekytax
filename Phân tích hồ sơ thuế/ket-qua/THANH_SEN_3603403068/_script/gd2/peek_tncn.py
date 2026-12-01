from collections import Counter
from xml.etree import ElementTree as ET
import build_gd1 as b
tag = lambda e: e.tag.split("}")[-1]
for p in sorted(b.RAW.rglob("*.xml")):
    n = p.name.upper()
    if "TNCN" not in n and "QTT" not in n and "_05" not in n and "KK" not in n:
        continue
    root = ET.parse(p).getroot()
    info = {tag(e): (e.text or "").strip() for e in root.iter() if tag(e) in ("maTKhai", "kyKKhai", "loaiTKhai", "soLan")}
    secs = Counter(tag(e) for e in root.iter() if len(e) and ("PL" in tag(e) or "BK" in tag(e).upper() or tag(e).startswith("CT")))
    print(p.relative_to(b.RAW).parts[0][:6], p.name[-52:], info.get("maTKhai"), info.get("kyKKhai"), info.get("loaiTKhai"), info.get("soLan"), dict(list(secs.items())[:6]))
    main = next((e for e in root.iter() if tag(e) in ("CTieuTKhaiChinh",)), None)
    if main is not None:
        print("    ", [(tag(x), x.text) for x in main.iter() if len(x) == 0 and (x.text or "").strip() not in ("", "0")][:22])
