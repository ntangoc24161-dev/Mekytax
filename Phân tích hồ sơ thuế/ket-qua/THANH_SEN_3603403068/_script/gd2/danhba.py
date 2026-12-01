"""Đọc danh bạ trạng thái NNT (SpreadsheetML, đuôi .xls). Chỉ đọc."""
from collections import Counter
from xml.etree import ElementTree as ET
import build_gd1 as b

SRC = b.RAW / "3. DU LIEU BO SUNG & TRA CUU QLT" / "3.2. Danh ba trang thai NNT" / "Danh ba NNT.xls"
NS = "{urn:schemas-microsoft-com:office:spreadsheet}"


def sheets():
    root = ET.parse(SRC).getroot()
    for ws in root.findall(f"{NS}Worksheet"):
        rows = []
        for row in ws.iter(f"{NS}Row"):
            line, col = {}, 0
            for cell in row.findall(f"{NS}Cell"):
                idx = cell.get(f"{NS}Index")
                col = int(idx) if idx else col + 1
                data = cell.find(f"{NS}Data")
                text = "".join(data.itertext()).strip() if data is not None else ""
                if text:
                    line[col] = text
                col += int(cell.get(f"{NS}MergeAcross") or 0)
            rows.append(line)
        yield ws.get(f"{NS}Name"), rows


if __name__ == "__main__":
    for name, rows in sheets():
        print("== sheet", name, "so dong", len(rows))
        for i, r in enumerate(rows[:8], 1):
            print(i, {k: v[:40] for k, v in r.items()})
        head = max(range(min(10, len(rows))), key=lambda i: len(rows[i]))
        for col, title in sorted(rows[head].items()):
            if "tr" in title.lower() and ("ạng" in title.lower() or "ang" in title.lower()):
                print("-- cot", col, title, Counter(r.get(col, "") for r in rows[head + 1:]).most_common(12))
