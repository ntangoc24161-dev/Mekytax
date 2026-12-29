# Dung bo mail merge Don xin chuyen phep 2026 cho To KT1.
# Doi so: <thu muc PHEP NAM 2026> <thu muc xuat>
import sys, os, re, copy, shutil, zipfile
import xlrd, docx, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Emu

sys.stdout.reconfigure(encoding="utf-8")
SRC_DIR, OUT_DIR = sys.argv[1], sys.argv[2]
os.makedirs(OUT_DIR, exist_ok=True)
XLS = os.path.join(SRC_DIR, "PHÉP NĂM 2026 (1).xls")
DOCX = os.path.join(SRC_DIR, "MẪU  DON XIN CHUYEN PHEP.docx")
OUT_XLSX = os.path.join(OUT_DIR, "01_DS_chuyen_phep_2026_KT1.xlsx")
OUT_PHOI = os.path.join(OUT_DIR, "02_Don_chuyen_phep_2026_KT1_MailMerge.docx")

# Thu tu 20 nguoi da chot (ho so DGXL nam 2026), ten theo bang phep cua HCTH
THU_TU = [
    "Nguyễn Trường Giang", "Nguyễn Anh Quân", "Nguyễn Hoàng Hà", "Đoàn Thanh Tùng",
    "Mai Ngọc Lân", "Nguyễn Thị Ánh Ngọc (1988)", "Hồ Hoàng Sơn", "Nguyễn Thị Nguyệt",
    "Nguyễn Thị Ngoan", "Nguyễn Vũ Quỳnh Như", "Lê Thị Mai (1992)", "Nguyễn Trần Thu Hà",
    "Trịnh Thị Thanh Hương", "Phạm Nguyễn Thu Hiền", "Võ Anh Tuấn", "Nguyễn Thị Ngọc Trâm",
    "Nguyễn Thị Ánh Ngọc (1990)", "Nguyễn Văn Thông", "Phan Thị Trinh", "Nguyễn Thị Hoa Miên",
]

def so(v):
    v = float(v)
    return str(int(v)) if v == int(v) else f"{v:.1f}".replace(".", ",")

# ---- 1. Doc bang phep ----
sh = xlrd.open_workbook(XLS).sheet_by_index(0)
kt1 = {}
for r in range(5, sh.nrows):
    row = [sh.cell_value(r, c) for c in range(7)]
    if str(row[3]).strip() == "KT1":
        kt1[str(row[1]).strip()] = dict(dong=r + 1, stt_hc=int(row[0]), chuc_vu=str(row[2]).strip(),
                                       p25=row[4], p26=row[5], tong=row[6])
thieu = [n for n in THU_TU if n not in kt1]
du = [n for n in kt1 if n not in THU_TU]
assert not thieu, thieu
print("KT1 tren bang phep:", len(kt1), "| loai ra:", du)

rows = []
for i, n in enumerate(THU_TU, 1):
    k = kt1[n]
    assert abs(float(k["p25"]) + float(k["p26"]) - float(k["tong"])) < 1e-9, n
    rows.append(dict(STT=i, HoTen=n, HoTenKy=re.sub(r"\s*\(\d{4}\)\s*$", "", n), ChucVu=k["chuc_vu"],
                     To="Tổ Kiểm tra thuế 1", Phep2025=so(k["p25"]), Phep2026=so(k["p26"]),
                     TongPhep=so(k["tong"]), SoNgayChuyen=so(k["tong"]),
                     _dong=k["dong"], _stt=k["stt_hc"]))

# ---- 2. Excel nguon ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "MailMerge"
cols = ["STT", "HoTen", "HoTenKy", "ChucVu", "To", "Phep2025", "Phep2026", "TongPhep", "SoNgayChuyen"]
ws.append(cols)
for r in rows:
    ws.append([r["STT"]] + [r[c] for c in cols[1:]])
for c in range(2, len(cols) + 1):
    for rr in range(2, len(rows) + 2):
        ws.cell(rr, c).number_format = "@"
thin = Side(style="thin"); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
for row in ws.iter_rows():
    for c in row:
        c.font = Font(name="Times New Roman", size=12, bold=(c.row == 1)); c.border = bd
        if c.row == 1: c.fill = PatternFill("solid", fgColor="DDEBF7")
for col, w in zip("ABCDEFGHI", [5, 30, 24, 16, 20, 10, 10, 10, 14]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"

w2 = wb.create_sheet("DoiChieu")
w2.append(["DANH SÁCH TỔ KT1 TRÊN BẢNG PHÉP HCTH (đến 28/12/2026) - ĐỐI CHIẾU"])
w2.append(["STT bảng HCTH", "Dòng Excel", "Họ và tên", "Chức vụ (HCTH)", "Phép 2025", "Phép 2026", "Tổng", "Trạng thái"])
for n, k in kt1.items():
    st = "Đưa vào mail merge" if n in THU_TU else "LOẠI: không còn thuộc Tổ KT1"
    if n == "Phan Thị Lài": st += " (ra tổ từ 01/04/2026)"
    if n == "Nguyễn Hoàng Minh": st += " (ra tổ từ 26/11/2026)"
    w2.append([k["stt_hc"], k["dong"], n, k["chuc_vu"], float(k["p25"]), float(k["p26"]), float(k["tong"]), st])
w2.append([])
w2.append(["Nguồn: PHÉP NĂM 2026 (1).xls, Sheet2. SoNgayChuyen mặc định = Tổng (2025 + 2026); sửa trực tiếp cột I sheet MailMerge nếu cá nhân xin chuyển ít hơn."])
for row in w2.iter_rows():
    for c in row: c.font = Font(name="Times New Roman", size=12, bold=(c.row <= 2))
for col, w in zip("ABCDEFGH", [8, 10, 30, 16, 10, 10, 10, 46]):
    w2.column_dimensions[col].width = w
wb.save(OUT_XLSX)

# ---- 3. Phoi Word ----
d = docx.Document(DOCX)

def rpr_of(run):
    rp = run._r.find(qn("w:rPr"))
    return copy.deepcopy(rp) if rp is not None else None

def mk_run(rpr, text=None, fld=None, instr=None):
    r = OxmlElement("w:r")
    if rpr is not None: r.append(copy.deepcopy(rpr))
    if fld:
        e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), fld); r.append(e)
    elif instr:
        e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = instr; r.append(e)
    else:
        e = OxmlElement("w:t"); e.set(qn("xml:space"), "preserve"); e.text = text; r.append(e)
    return r

def field_runs(rpr, name):
    return [mk_run(rpr, fld="begin"), mk_run(rpr, instr=f" MERGEFIELD {name} \\* MERGEFORMAT "),
            mk_run(rpr, fld="separate"), mk_run(rpr, text=f"«{name}»"), mk_run(rpr, fld="end")]

def replace_runs(par, idx_from, idx_to, pieces):
    """Thay cac run [idx_from..idx_to] bang pieces: chuoi = chu, ('F', ten) = truong tron."""
    runs = par.runs
    rpr = rpr_of(runs[idx_from])
    anchor = runs[idx_from]._r
    new = []
    for p in pieces:
        new += field_runs(rpr, p[1]) if isinstance(p, tuple) else [mk_run(rpr, text=p)]
    for e in new:
        anchor.addprevious(e)
    for r in runs[idx_from:idx_to + 1]:
        r._r.getparent().remove(r._r)

def find_run(par, text, start=0):
    for i, r in enumerate(par.runs):
        if i >= start and r.text == text: return i
    raise ValueError(f"khong thay run {text!r} trong: {par.text!r}")

P = d.paragraphs
assert P[12].text.startswith("Tôi tên là") and P[13].text.startswith("Hiện đang công tác")
assert "2025" in P[14].text and "2026" in P[15].text and "2027" in P[16].text
# Toi ten la
i = find_run(P[12], "……………"); replace_runs(P[12], i, i, [("F", "HoTenKy"), "."])
# Hien dang cong tac tai to ...
i = find_run(P[13], "tổ"); replace_runs(P[13], i, i + 1, [("F", "To"), "."])
# Phep 2025, 2026
i = find_run(P[14], "…"); replace_runs(P[14], i, i, [("F", "Phep2025")])
i = find_run(P[15], "…"); replace_runs(P[15], i, i, [("F", "Phep2026")])
# so ngay chuyen
i = find_run(P[16], ":"); replace_runs(P[16], i, i + 2, [": ", ("F", "SoNgayChuyen")])
# chu "to Kiem tra 1" cuoi doan 17 -> thong nhat "Tổ Kiểm tra thuế 1"
i = find_run(P[17], "tổ"); assert P[17].runs[i + 2].text == "Kiểm" and P[17].runs[i + 4].text == "tra"
replace_runs(P[17], i, i + 5, ["Tổ Kiểm tra thuế 1"])

cells = d.tables[0].rows[0].cells
# Xac nhan HCTH
cp = cells[1].paragraphs[1]
i = find_run(cp, "………………"); j = find_run(cp, ".... ")
replace_runs(cp, i, j, [("F", "HoTen"), " còn ", ("F", "TongPhep"), " "])
# Lanh dao to: sua loi go
for r in cells[2].paragraphs[5].runs:
    if r.text == "Trưởng": r.text = "Trường"
# Nguoi lam don
cp = cells[3].paragraphs[5]
replace_runs(cp, 0, len(cp.runs) - 1, [("F", "HoTenKy")])

# Kho A4, giu le
s = d.sections[0]
s.page_width, s.page_height = Emu(7560310), Emu(10692130)
d.save(OUT_PHOI)

# ---- 4. Nhung mailMerge vao settings.xml ----
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
xp = os.path.abspath(OUT_XLSX).replace("/", "\\")
conn = (f"Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source={xp};Mode=Read;"
        "Extended Properties=&quot;HDR=YES;IMEX=1;&quot;;")
mm = (f'<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/><w:dataType w:val="native"/>'
      f'<w:connectString w:val="{conn}"/><w:query w:val="SELECT * FROM `MailMerge$` "/><w:viewMergedData/>'
      f'<w:odso><w:udl w:val="{conn}"/><w:table w:val="MailMerge$"/><w:src r:id="rIdMM1"/>'
      f'<w:colDelim w:val="9"/><w:type w:val="database"/><w:fHdr/></w:odso></w:mailMerge>')
BEFORE = ["writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
          "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
          "printFractionalCharacterWidth", "printFormsData", "embedTrueTypeFonts", "embedSystemFonts",
          "saveSubsetFonts", "saveFormsData", "mirrorMargins", "alignBordersAndEdges",
          "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors",
          "hideGrammaticalErrors", "activeWritingStyle", "proofState", "formsDesign", "attachedTemplate",
          "linkStyles", "stylePaneFormatFilter", "stylePaneSortMethod", "documentType"]
tmp = OUT_PHOI + ".tmp"
with zipfile.ZipFile(OUT_PHOI) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
    names = zi.namelist()
    for n in names:
        data = zi.read(n)
        if n == "word/settings.xml":
            x = data.decode("utf-8")
            assert "<w:mailMerge" not in x
            pos = None
            for tag in BEFORE:
                for m in re.finditer(rf"<w:{tag}\b[^>]*?(/>|>.*?</w:{tag}>)", x, re.S):
                    pos = max(pos or 0, m.end())
            if pos is None:
                pos = re.search(r"<w:settings\b[^>]*>", x).end()
            x = x[:pos] + mm + x[pos:]
            data = x.encode("utf-8")
        zo.writestr(n, data)
    rel = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
           '<Relationship Id="rIdMM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource" '
           f'Target="file:///{xp.replace(" ", "%20")}" TargetMode="External"/></Relationships>')
    assert "word/_rels/settings.xml.rels" not in names
    zo.writestr("word/_rels/settings.xml.rels", rel)
os.replace(tmp, OUT_PHOI)
print("OK", OUT_XLSX, OUT_PHOI)
for r in rows:
    print(r["STT"], r["HoTen"], r["Phep2025"], r["Phep2026"], r["TongPhep"])
