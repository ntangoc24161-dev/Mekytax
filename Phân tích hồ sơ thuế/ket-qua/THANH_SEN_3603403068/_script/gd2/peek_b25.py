import build_gd1 as b
import sys
sys.path.insert(0, str(b.ENGINE))
from ingest.xml_tkhai import parse_xml
import build_gd1b as p
for f in sorted(b.RAW.rglob("*BCTC-01012025*.xml")):
    rows = []
    t = parse_xml(f)
    p.in04_rows(t, None) if False else None
    from xml.etree import ElementTree as ET
    root = ET.parse(f).getroot()
    tag = lambda e: e.tag.split("}")[-1]
    out = {}
    for sec in root.iter():
        name = tag(sec)
        if name in ("SoCuoiNam", "SoNamNay"):
            for x in sec:
                if tag(x) in ("ct11", "ct140", "ct141", "ct10", "ct20", "ct270"):
                    out[(name, tag(x))] = x.text
    print(f.parent.parent.name[:14], "|", f.parent.name[:14], out)
