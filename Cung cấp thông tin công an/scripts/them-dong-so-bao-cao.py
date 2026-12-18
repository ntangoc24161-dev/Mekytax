#!/usr/bin/env python3
"""Thêm dòng mới vào cuối sổ NHAP_HO_SO (Bao_cao_cong_van.xlsx) bằng XML, không openpyxl.save.

- Clone dòng mẫu (mặc định 981) làm khung công thức, dịch tham chiếu tương đối.
- Cột BA dùng công thức chuẩn lấy từ dòng 6 (không copy công thức đã lệch ở dòng mẫu).
- Dòng nối tiếp (cùng CV, DN thứ 2 trở đi): để trống B và C:I, chỉ ghi J:M, O, Q, R.
- Xoá calcChain (Excel tự dựng lại), cập nhật dimension / autoFilter / _FilterDatabase.
- Chạy validate_bytes của ghi-so-bao-cao-an-toan.py trước khi ghi ra file.

Dùng:
  python3 them-dong-so-bao-cao.py --in song.xlsx --out song-append.xlsx --spec spec.json [--template-row 981]

spec.json: danh sách dòng, mỗi dòng dict với khoá N (số dòng), và các cột
  B,C,D,E,G,H,I,J,K,L,M,O,Q,R (giá trị: số nguyên = số, chuỗi = text).
"""
import argparse
import importlib.util
import json
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
_spec = importlib.util.spec_from_file_location("ghi", HERE / "ghi-so-bao-cao-an-toan.py")
ghi = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(ghi)

SHEET2 = "xl/worksheets/sheet2.xml"
SST = "xl/sharedStrings.xml"
WB = "xl/workbook.xml"
RELS = "xl/_rels/workbook.xml.rels"
CT = "[Content_Types].xml"
CALC = "xl/calcChain.xml"

CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"(?:[^>]*?/>|[^>]*>.*?</c>)', re.S)
REF_RE = re.compile(r"(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![0-9A-Za-z_(])")
PLAIN_NUM = re.compile(r"^\d+$")


def col_idx(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def shift_formula(f: str, delta: int, last_abs_from: int = 0, last_abs_to: int = 0) -> str:
    """Dịch tham chiếu dòng tương đối; ngoài chuỗi literal "...". Tham chiếu tuyệt đối $n giữ nguyên,
    trừ khi bằng last_abs_from thì đổi thành last_abs_to."""
    parts = f.split('"')

    def rep(m):
        d1, col, d2, row = m.groups()
        r = int(row)
        if d2 == "$":
            if last_abs_from and r == last_abs_from:
                r = last_abs_to
        else:
            r = r + delta
        return f"{d1}{col}{d2}{r}"

    for i in range(0, len(parts), 2):
        parts[i] = REF_RE.sub(rep, parts[i])
    return '"'.join(parts)


def row_xml(sheet: str, r: int) -> str:
    m = re.search(rf'<row r="{r}"[^>]*>.*?</row>', sheet, re.S)
    if not m:
        raise SystemExit(f"không thấy dòng {r}")
    return m.group(0)


def cell_styles(row: str) -> dict:
    out = {}
    for cm in CELL_RE.finditer(row):
        s = re.search(r'\ss="(\d+)"', cm.group(0))
        if s:
            out[cm.group(1)] = s.group(1)
    return out


def build_row(tmpl: str, n: int, tmpl_row: int, sets: dict, styles: dict, ba_f: str, holder: dict,
              abs_to: int) -> str:
    m = re.match(r"(<row [^>]*>)(.*)</row>$", tmpl, re.S)
    tag, body = m.group(1), m.group(2)
    tag = re.sub(r'\br="\d+"', f'r="{n}"', tag, count=1)
    delta = n - tmpl_row
    out = {}
    for cm in CELL_RE.finditer(body):
        col, whole = cm.group(1), cm.group(0)
        if col == "BA":
            continue
        fm = re.search(r"<f[^>]*>(.*?)</f>", whole, re.S)
        s = re.search(r'\ss="(\d+)"', whole)
        sa = f' s="{s.group(1)}"' if s else ""
        if fm:
            if 't="shared"' in whole:
                raise SystemExit(f"dòng mẫu có công thức shared ở {col}; cần xử lý riêng")
            out[col] = f'<c r="{col}{n}"{sa}><f>{shift_formula(fm.group(1), delta, tmpl_row, abs_to)}</f></c>'
        else:
            out[col] = f'<c r="{col}{n}"{sa}/>'
    # BA chuẩn
    sba = styles.get("BA")
    sba_a = f' s="{sba}"' if sba else ""
    out["BA"] = f'<c r="BA{n}"{sba_a}><f>{shift_formula(ba_f, n - 6)}</f></c>'
    for col, (kind, val) in sets.items():
        st = styles.get(col)
        sa = f' s="{st}"' if st else ""
        if kind == "t":
            holder["sst"], idx = ghi._append_sst_string(holder["sst"], val)
            out[col] = f'<c r="{col}{n}"{sa} t="s"><v>{idx}</v></c>'
        else:
            out[col] = f'<c r="{col}{n}"{sa}><v>{val}</v></c>'
    body2 = "".join(out[c] for c in sorted(out, key=col_idx))
    return f"{tag}{body2}</row>"


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--in", dest="inp", required=True)
    ap.add_argument("--out", dest="out", required=True)
    ap.add_argument("--spec", required=True)
    ap.add_argument("--template-row", type=int, default=981)
    ap.add_argument("--dry", action="store_true", help="chỉ in công thức sinh ra, không ghi file")
    a = ap.parse_args(argv)

    spec = json.loads(Path(a.spec).read_text(encoding="utf-8"))
    names, infos, data = ghi._read_workbook(Path(a.inp))
    sheet = data[SHEET2].decode("utf-8")
    sst = data[SST]

    last_new = max(r["N"] for r in spec)
    first_new = min(r["N"] for r in spec)
    if re.search(rf'<row r="{first_new}"', sheet):
        raise SystemExit(f"dòng {first_new} đã tồn tại trong sổ; dừng để không ghi đè")
    if a.template_row + 1 != first_new:
        raise SystemExit("dòng mới phải nối ngay sau dòng mẫu")

    tmpl = row_xml(sheet, a.template_row)
    styles_src = row_xml(sheet, a.template_row - 1)
    styles = cell_styles(styles_src)
    for col, s in cell_styles(tmpl).items():
        styles.setdefault(col, s)
    ba6 = re.search(r'<c r="BA6"[^>]*>.*?<f[^>]*>(.*?)</f>', sheet, re.S)
    if not ba6:
        raise SystemExit("không đọc được công thức BA6")
    ba_f = ba6.group(1)

    holder = {"sst": sst}
    new_rows = []
    for spec_row in spec:
        n = spec_row["N"]
        sets = {}
        for col, val in spec_row.items():
            if col == "N" or val is None:
                continue
            if isinstance(val, int) and not isinstance(val, bool):
                sets[col] = ("n", val)
            else:
                sets[col] = ("t", str(val))
        new_rows.append(build_row(tmpl, n, a.template_row, sets, styles, ba_f, holder, last_new))

    if a.dry:
        print(new_rows[0][:1500])
        return 0

    # chèn dòng sau dòng mẫu
    end_tag = re.search(rf'<row r="{a.template_row}"[^>]*>.*?</row>', sheet, re.S)
    sheet = sheet[: end_tag.end()] + "".join(new_rows) + sheet[end_tag.end():]
    old_dim = f"A1:BG{a.template_row}"
    new_dim = f"A1:BG{last_new}"
    if sheet.count(f'<dimension ref="{old_dim}"/>') != 1:
        raise SystemExit("không thấy dimension đúng dạng")
    sheet = sheet.replace(f'<dimension ref="{old_dim}"/>', f'<dimension ref="{new_dim}"/>', 1)
    old_af = f'<autoFilter ref="A4:BG{a.template_row}"'
    if sheet.count(old_af) != 1:
        raise SystemExit("không thấy autoFilter đúng dạng")
    sheet = sheet.replace(old_af, f'<autoFilter ref="A4:BG{last_new}"', 1)
    data[SHEET2] = sheet.encode("utf-8")

    wb = data[WB].decode("utf-8")
    old_fd = f"NHAP_HO_SO!$A$4:$BG${a.template_row}"
    if wb.count(old_fd) != 1:
        raise SystemExit("không thấy _FilterDatabase NHAP_HO_SO đúng dạng")
    wb = wb.replace(old_fd, f"NHAP_HO_SO!$A$4:$BG${last_new}", 1)
    data[WB] = wb.encode("utf-8")

    # bỏ calcChain để Excel dựng lại
    if CALC in data:
        del data[CALC]
        names = [n for n in names if n != CALC]
        rels = data[RELS].decode("utf-8")
        rels = re.sub(r'<Relationship [^>]*Target="calcChain.xml"[^>]*/>', "", rels)
        data[RELS] = rels.encode("utf-8")
        ct = data[CT].decode("utf-8")
        ct = re.sub(r'<Override [^>]*PartName="/xl/calcChain.xml"[^>]*/>', "", ct)
        data[CT] = ct.encode("utf-8")

    data[SST] = holder["sst"]
    report = ghi.write_safe_xlsx(names, infos, data, Path(a.out))
    print("ghi:", report.get("path"), "md5", report.get("md5"), "size", report.get("size"))
    print("validate:", {k: report[k] for k in report if k in ("ok", "issues", "sst_count", "charts")})
    return 0 if report.get("ok", True) else 1


if __name__ == "__main__":
    sys.exit(main())
