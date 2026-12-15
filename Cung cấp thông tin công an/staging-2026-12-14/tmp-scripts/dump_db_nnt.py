# Stream-parse SpreadsheetML DB NNT.xls -> TSV of sheet NNT rows (cells expanded by ss:Index)
import sys, json
import xml.etree.ElementTree as ET
SRC = sys.argv[1]
OUT = sys.argv[2]
NS = "{urn:schemas-microsoft-com:office:spreadsheet}"
sheets_seen = []
out = open(OUT, "w", encoding="utf-8", newline="")
cur_sheet = None
row_no = 0
ctx_count = 0
for ev, el in ET.iterparse(SRC, events=("start", "end")):
    tag = el.tag
    if ev == "start" and tag == NS + "Worksheet":
        cur_sheet = el.get(NS + "Name")
        sheets_seen.append(cur_sheet)
        row_no = 0
        print("SHEET START:", cur_sheet, flush=True)
        continue
    if ev == "end" and tag == NS + "Row" and cur_sheet == "NNT":
        row_no += 1
        cells = {}
        col = 0
        for c in el.findall(NS + "Cell"):
            idx = c.get(NS + "Index")
            col = int(idx) if idx else col + 1
            d = c.find(NS + "Data")
            v = "" if d is None or d.text is None else d.text
            cells[col] = v.replace("\t", " ").replace("\n", " ").replace("\r", " ")
        if cells:
            mx = max(cells)
            line = [cells.get(i, "") for i in range(1, mx + 1)]
            out.write(str(row_no) + "\t" + "\t".join(line) + "\n")
        el.clear()
    elif ev == "end" and tag == NS + "Worksheet":
        print("SHEET END:", cur_sheet, "rows", row_no, flush=True)
        el.clear()
        cur_sheet_done = True
out.close()
print("sheets:", sheets_seen)
