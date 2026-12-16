#!/usr/bin/env python3
"""Điền / thêm dòng cho sổ Bao_cao_cong_van.xlsx (sheet2 NHAP_HO_SO) an toàn.

Không dùng openpyxl.save (mất chart DASHBOARD). Chỉ vá XML sheet2 + sharedStrings,
đóng gói lại bằng ghi-so-bao-cao-an-toan.write_safe_xlsx (ZipInfo Windows).

Cách làm:
- Với mỗi dòng trong SPEC: nếu dòng đã có thì giữ ô cũ, ghi đè ô có trong "values";
  nếu chưa có thì tạo dòng mới theo style của dòng mẫu.
- Cột công thức (A và AE..BG của dòng mẫu) được nhân lại cho đúng số dòng đích:
  dịch tham chiếu tương đối theo độ lệch dòng/cột, giải mã công thức shared
  từ ô master. Ô công thức không để cache <v>; workbook đặt fullCalcOnLoad.

Lệnh:
  python3 -I ghi-so-put-row.py --in SRC.xlsx --out DST.xlsx --spec SPEC.json

SPEC (JSON):
  {"rows": [
     {"row": 949, "template": 943, "values": {"D": {"date": "28/10/2026"}, "Q": {"num": 46371}}},
     {"row": 960, "template": 943, "values": {"B": {"num": 324}, "C": {"text": "3071/YC-ANDT-D2"}}}
  ]}
Kiểu giá trị: text | num | date (dd/mm/yyyy -> số serial Excel) | blank.
"""
from __future__ import annotations

import argparse
import datetime as dt
import importlib.util
import json
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
_spec = importlib.util.spec_from_file_location("ghiso", HERE / "ghi-so-bao-cao-an-toan.py")
g = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(g)

SHEET2 = g.SHEET2
SST = g.SST

REF = re.compile(r"(?<![A-Za-z0-9_$!.])(\$?)([A-Z]{1,3})(\$?)([0-9]+)(?![A-Za-z0-9_(])")
CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(/>|>(.*?)</c>)', re.S)
MASTER = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?><f t="shared" ref="[^"]*" si="(\d+)"[^>]*>([^<]*)</f>')
SHARED_CHILD = re.compile(r'<f t="shared" si="(\d+)"\s*/>')
FORMULA = re.compile(r"<f(?: [^>]*)?>([^<]*)</f>")
LAST_COL = "BG"


def col2n(c: str) -> int:
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def n2col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def shift(text: str, dr: int, dc: int) -> str:
    def rep(m: re.Match) -> str:
        dcol, col, drow, row = m.groups()
        if not dcol:
            col = n2col(col2n(col) + dc)
        if not drow:
            row = str(int(row) + dr)
        return f"{dcol}{col}{drow}{row}"

    return REF.sub(rep, text)


def serial(ddmmyyyy: str) -> int:
    d = dt.datetime.strptime(ddmmyyyy, "%d/%m/%Y")
    return (d - dt.datetime(1899, 12, 30)).days


def find_row(sheet: str, r: int):
    return re.search(rf'<row r="{r}"([^>]*?)(/>|>(.*?)</row>)', sheet, re.S)


def parse_cells(body: str) -> dict:
    out = {}
    for m in CELL.finditer(body or ""):
        col, _, attrs, _, inner = m.group(1), m.group(2), m.group(3), m.group(4), m.group(5)
        sm = re.search(r'\bs="(\d+)"', attrs or "")
        out[col] = {"xml": m.group(0), "s": sm.group(1) if sm else None, "inner": inner or ""}
    return out


def build_masters(sheet: str) -> dict:
    masters = {}
    for m in MASTER.finditer(sheet):
        masters[m.group(3)] = {"text": m.group(4), "row": int(m.group(2)), "col": m.group(1)}
    return masters


def template_formulas(sheet: str, trow: int, masters: dict) -> dict:
    """col -> (text_escaped, base_row, base_col) cho các ô công thức của dòng mẫu."""
    rm = find_row(sheet, trow)
    if not rm:
        raise SystemExit(f"Không thấy dòng mẫu {trow}")
    cells = parse_cells(rm.group(3) or "")
    out = {}
    for col, info in cells.items():
        inner = info["inner"]
        if "<f" not in inner:
            continue
        shared = SHARED_CHILD.search(inner)
        if shared:
            master = masters.get(shared.group(1))
            if not master:
                raise SystemExit(f"Thiếu master shared si={shared.group(1)} ({col}{trow})")
            out[col] = (master["text"], master["row"], col2n(master["col"]))
        else:
            fm = FORMULA.search(inner)
            if not fm:
                raise SystemExit(f"Không đọc được công thức {col}{trow}")
            out[col] = (fm.group(1), trow, col2n(col))
    return out


def formula_cell(col: str, r: int, tf: tuple, style: str | None) -> str:
    text, br, bc = tf
    f = shift(text, r - br, col2n(col) - bc)
    sattr = f' s="{style}"' if style else ""
    return f'<c r="{col}{r}"{sattr}><f>{f}</f></c>'


def value_cell(col: str, r: int, kind: str, val, style: str | None, sst: bytes):
    sattr = f' s="{style}"' if style else ""
    if kind == "blank":
        return f'<c r="{col}{r}"{sattr}/>', sst
    if kind == "num":
        return f'<c r="{col}{r}"{sattr}><v>{val}</v></c>', sst
    if kind == "date":
        return f'<c r="{col}{r}"{sattr}><v>{serial(val)}</v></c>', sst
    if kind == "text":
        sst, idx = g._append_sst_string(sst, str(val))
        return f'<c r="{col}{r}"{sattr} t="s"><v>{idx}</v></c>', sst
    raise SystemExit(f"Kiểu giá trị lạ: {kind}")


def apply_row(sheet: str, sst: bytes, masters: dict, tformulas: dict, trow_cells: dict, item: dict, log: list):
    r = int(item["row"])
    values = item.get("values", {})
    existing = find_row(sheet, r)
    if existing:
        row_attrs = existing.group(1) or ""
        cells = parse_cells(existing.group(3) or "")
    else:
        row_attrs = ' spans="1:59" x14ac:dyDescent="0.45"'
        cells = {}
        for col, s in trow_cells.items():
            cells[col] = {"xml": "", "s": s, "inner": ""}

    out = {}
    for col, info in cells.items():
        if info["xml"]:
            out[col] = info["xml"]
        elif info["s"]:
            out[col] = f'<c r="{col}{r}" s="{info["s"]}"/>'
    styles = {col: info["s"] for col, info in cells.items()}

    for col, tf in tformulas.items():
        st = styles.get(col) or trow_cells.get(col)
        out[col] = formula_cell(col, r, tf, st)

    for col, spec in values.items():
        kind = next(iter(spec))
        val = spec[kind]
        st = styles.get(col) or trow_cells.get(col)
        xml, sst = value_cell(col, r, kind, val, st, sst)
        out[col] = xml
        log.append(f"{col}{r}={kind}:{val}")

    ordered = sorted(out.items(), key=lambda kv: col2n(kv[0]))
    new_row = f'<row r="{r}"{row_attrs}>' + "".join(x for _, x in ordered if x) + "</row>"

    if existing:
        sheet = sheet[: existing.start()] + new_row + sheet[existing.end():]
    else:
        nums = [(int(m.group(1)), m.start()) for m in re.finditer(r'<row r="(\d+)"', sheet)]
        after = [pos for n, pos in nums if n > r]
        if after:
            pos = after[0]
            sheet = sheet[:pos] + new_row + sheet[pos:]
        else:
            pos = sheet.index("</sheetData>")
            sheet = sheet[:pos] + new_row + sheet[pos:]
    return sheet, sst


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--in", dest="src", required=True)
    ap.add_argument("--out", dest="dst", required=True)
    ap.add_argument("--spec", required=True)
    a = ap.parse_args()

    spec = json.loads(Path(a.spec).read_text(encoding="utf-8"))
    names, infos, data = g._read_workbook(Path(a.src))
    sheet = data[SHEET2].decode("utf-8")
    sst = data[SST]
    masters = build_masters(sheet)

    log: list = []
    tmpl_cache: dict = {}
    for item in spec["rows"]:
        t = int(item.get("template", 943))
        if t not in tmpl_cache:
            tf = template_formulas(sheet, t, masters)
            trm = find_row(sheet, t)
            tcells = parse_cells(trm.group(3) or "")
            tstyles = {c: i["s"] for c, i in tcells.items()}
            tmpl_cache[t] = (tf, tstyles)
        tf, tstyles = tmpl_cache[t]
        sheet, sst = apply_row(sheet, sst, masters, tf, tstyles, item, log)
        masters = build_masters(sheet)

    data[SHEET2] = sheet.encode("utf-8")
    data[SST] = sst
    wb = data.get("xl/workbook.xml", b"")
    if b"<calcPr" in wb and b"fullCalcOnLoad" not in wb:
        data["xl/workbook.xml"] = wb.replace(b"<calcPr", b'<calcPr fullCalcOnLoad="1"', 1)

    report = g.write_safe_xlsx(names, infos, data, Path(a.dst))
    report["cells_written"] = len(log)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["ok"] else 2


if __name__ == "__main__":
    sys.exit(main())
