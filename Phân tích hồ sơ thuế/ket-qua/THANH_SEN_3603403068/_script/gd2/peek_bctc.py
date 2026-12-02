import sys
from pathlib import Path
import build_gd1 as b
sys.path.insert(0, str(b.ENGINE))
from ingest.xml_tkhai import parse_xml
from xml.etree import ElementTree as ET
tag = lambda e: e.tag.split("}")[-1]
for p in sorted(b.RAW.rglob("*.xml")):
    root = ET.parse(p).getroot()
    info = {tag(e): (e.text or "").strip() for e in root.iter() if tag(e) in ("maTKhai", "tenTKhai", "kyKKhai", "loaiTKhai", "soLan", "ngayKy")}
    if "BCTC" not in p.name.upper() and "TÀI CHÍNH" not in info.get("tenTKhai", "").upper():
        continue
    if info.get("kyKKhai") not in ("2024", "2025"):
        continue
    print(p.relative_to(b.RAW).parts[0][:12], p.name[-58:], info.get("kyKKhai"), info.get("loaiTKhai"), info.get("soLan"), info.get("ngayKy"))
import build_kq22 as k
seen = {}
for x in k.load(k.K11, "IN04_BCTC_TNDN"):
    if str(x["Nam"]) in ("2024", "2025") and x["Bao_cao"] == "KQKD" and str(x["Ma_so"]).zfill(2) == "11":
        print("IN04 KQKD11", x["Nam"], x["So_nam_nay"], str(x["File_nguon"])[-58:])
