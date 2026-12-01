from xml.etree import ElementTree as ET
import openpyxl, json
import build_gd1 as b
import match_risk as mr
tag = lambda e: e.tag.split("}")[-1]
p = next(b.RAW.rglob("*05_QTT_TNCN_TT80-Y2025-L01*"))
root = ET.parse(p).getroot()
for pl in root.iter():
    if tag(pl).startswith("PLuc_05"):
        det = [e for e in pl.iter() if tag(e) == "BKeCTietCNhan"]
        print("==", tag(pl), len(det))
        if det:
            print("  dong:", [(tag(x), (x.text or "")[:14]) for x in det[0].iter() if len(x) == 0])
        print("  tong:", [(tag(x), x.text) for ch in pl if tag(ch) != "BKeCTietCNhan" for x in ch.iter() if len(x) == 0 and x.text and "BKe" not in tag(ch)][:20])
main = next(e for e in root.iter() if tag(e) == "CTieuTKhaiChinh")
print("main:", [(tag(x), x.text) for x in main.iter() if len(x) == 0])
risk = json.load(open("risk.json", encoding="utf-8"))
m = "0100110768024"
print("NCC", m, risk["mua"].get(m))
for r in openpyxl.load_workbook(mr.F_CV, read_only=True, data_only=True)["F1"].iter_rows(min_row=8, values_only=True):
    if m in mr.msts(r[1]):
        print("F1 row:", [str(x)[:40] for x in r[:14] if x not in (None, "")])
