"""In phân công KT1 theo nhóm (cách A, chốt overlay 08/12/2026).

Bản in cho nhóm = bản sao scan công văn gốc, đóng lên trang 1:
NHÓM n (tên ngắn thành viên), MST + tên công ty KT1, ngày giao cần cung cấp.
Nếu cùng CV còn DN KT2/KT3: thêm 1 dòng ghi chú ngắn (không liệt kê tên DN đó).
Không đóng họ tên đầy đủ. Không ghi đè file gốc trong thư mục CV.
Phiếu nội bộ Nhom_n.pdf là tờ riêng (chỉ DN KT1). Không in theo cán bộ.
Lọc: Tổ = KT1, cột N = Nhóm 1..4.
Mặc định trạng thái Mới. --reprint lấy thêm Đang xử lý (in lại).
--so-cv lọc đúng một số công văn (khớp chứa).

Dùng:
  python scripts/in_phieu_nhom_kt1.py
  python scripts/in_phieu_nhom_kt1.py --reprint --so-cv C46027
Không đổi cột O. Chốt in mới ghi sổ.
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import shutil
from collections import defaultdict
from pathlib import Path

import openpyxl
import pymupdf

XLSX = Path(r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx")
ROOT = XLSX.parent / "1. CUNG CAP CONG AN NAM 2026"
OUT = Path(
    r"D:\SECOND BRAIN\javis-os\brains\Cung cấp thông tin công an\exports\in-phan-cong-kt1"
)
DRIVE = Path(r"I:\My Drive\KIEM SOAT HSO CUNG CAP\IN PHAN CONG")
FONT = Path(r"C:\Windows\Fonts\arial.ttf")
FONTB = Path(r"C:\Windows\Fonts\arialbd.ttf")

NHOM = {
    1: ["Nguyễn Anh Quân", "Trịnh Thị Thanh Hương", "Nguyễn Thị Hoa Miên", "Võ Anh Tuấn"],
    2: ["Đoàn Thanh Tùng", "Nguyễn Thị Ngoan", "Phạm Nguyễn Thu Hiền", "Nguyễn Thị Nguyệt"],
    3: ["Nguyễn Hoàng Hà", "Nguyễn Trần Thu Hà", "Nguyễn Thị Ngọc Trâm", "Nguyễn Văn Thông"],
    4: ["Mai Ngọc Lân", "Nguyễn Vũ Quỳnh Như", "Phan Thị Trinh", "Hồ Hoàng Sơn"],
}
TEN_NGAN = {
    1: "Quân, Hương, Miên, Tuấn",
    2: "Tùng, Ngoan, Hiền, Nguyệt",
    3: "Hà, Thu Hà, Trâm, Thông",
    4: "Lân, Như, Trinh, Sơn",
}


def nhom_label(n: int) -> str:
    return f"NHÓM {n} ({TEN_NGAN[n]})"


def cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    s = str(v).strip()
    if s.lower() in ("none", "nan"):
        return ""
    return s


def chuan_hoa_to(to: str) -> str:
    t = " ".join(cell(to).upper().split())
    if t in {"KT1", "KT2", "KT3"}:
        return t
    return t


def ghi_chu_to_khac(counts: dict[str, int]) -> str:
    """Một dòng ngắn khi CV còn DN KT2/KT3. Không liệt kê tên công ty."""
    parts = []
    for to in ("KT2", "KT3"):
        n = int(counts.get(to) or 0)
        if n:
            parts.append(f"{n} DN {to}")
    if not parts:
        return ""
    return "Ghi chú: CV còn " + ", ".join(parts) + " (không giao nhóm này)."


def find_cv_pdf(folder_no, so_cv) -> Path | None:
    num = re.match(r"\s*[A-Za-z]?(\d+)", str(so_cv or ""))
    cands = (
        [d for d in ROOT.iterdir() if d.is_dir() and d.name.startswith(f"{folder_no}.")]
        if folder_no
        else []
    )
    for d in cands:
        pdfs = sorted(d.glob("*.pdf"), key=lambda p: -p.stat().st_size)
        # Bỏ thư chuyển của Thuế TP (QLDN...): bản in phải là công văn Công an
        pdfs = [p for p in pdfs if not p.name.upper().startswith("QLDN")] or pdfs
        pdfs = [
            p
            for p in pdfs
            if num and num.group(1) in p.name and "TRIEN KHAI" not in p.name.upper()
        ] or pdfs
        if pdfs:
            return pdfs[0]
    return None


def stamp_cv(src: Path, jobs: list[dict], dest: Path) -> int:
    """Copy original scan; stamp group, KT1 companies, handover date on page 1.

    Nếu cùng CV còn DN KT2/KT3: thêm 1 dòng ghi chú ngắn (không liệt kê tên DN đó).
    """
    doc = pymupdf.open(src)
    pg = doc[0]
    nhom = jobs[0]["nhom"]
    giao = next((j["ngay_giao"] for j in jobs if j["ngay_giao"]), "")
    note = next((j.get("ghi_chu_to") for j in jobs if j.get("ghi_chu_to")), "") or ""
    dns = []
    for j in jobs:
        mst = j.get("mst") or ""
        ten = j.get("ten") or ""
        if mst or ten:
            dns.append(f"MST {mst}  {ten}".strip() if mst else ten)
    if not dns:
        dns = ["[CHƯA XÁC ĐỊNH] công ty"]
    k = pg.rect.width / 595.0
    pad_x = 10 * k
    line1 = (
        f"{nhom_label(nhom)}     Ngày giao cần cung cấp: {giao or '[CHƯA XÁC ĐỊNH]'}"
    )
    fnt = pymupdf.Font(fontfile=str(FONTB))
    avail = pg.rect.width - 2 * pad_x
    fs_h = 13 * k
    fs_b = 10 * k
    fs_n = 9 * k
    tl1 = fnt.text_length(line1, fontsize=fs_h)
    if tl1 > avail:
        fs_h = fs_h * avail / tl1 * 0.98
    for t in dns:
        tl = fnt.text_length(t, fontsize=fs_b)
        if tl > avail:
            fs_b = min(fs_b, fs_b * avail / tl * 0.98)
    if note:
        tl = fnt.text_length(note, fontsize=fs_n)
        if tl > avail:
            fs_n = min(fs_n, fs_n * avail / tl * 0.98)
    note_h = (fs_n * 1.35) if note else 0
    bar_h = (6 * k) + fs_h * 1.4 + len(dns) * (fs_b * 1.35) + note_h + (8 * k)
    # Thu trang 1 xuống dưới dải phân công để không che chữ công văn gốc
    out = pymupdf.open()
    w, h = pg.rect.width, pg.rect.height
    pg = out.new_page(width=w, height=h)
    pg.show_pdf_page(pymupdf.Rect(0, bar_h, w, h), doc, 0)
    if len(doc) > 1:
        out.insert_pdf(doc, from_page=1)
        pg = out[0]
    pg.draw_rect(
        pymupdf.Rect(0, bar_h - 0.8 * k, pg.rect.width, bar_h),
        color=(0, 0, 0),
        width=0.8,
        fill=(0, 0, 0),
    )
    y = 5 * k
    pg.insert_textbox(
        pymupdf.Rect(pad_x, y, pg.rect.width - pad_x, y + fs_h * 1.45),
        line1,
        fontname="arialbd",
        fontfile=str(FONTB),
        fontsize=fs_h,
        align=0,
        color=(0, 0, 0),
    )
    y += fs_h * 1.4
    for t in dns:
        pg.insert_textbox(
            pymupdf.Rect(pad_x, y, pg.rect.width - pad_x, y + fs_b * 1.4),
            t,
            fontname="arialbd",
            fontfile=str(FONTB),
            fontsize=fs_b,
            align=0,
            color=(0, 0, 0),
        )
        y += fs_b * 1.35
    if note:
        pg.insert_textbox(
            pymupdf.Rect(pad_x, y, pg.rect.width - pad_x, y + fs_n * 1.4),
            note,
            fontname="arialbd",
            fontfile=str(FONTB),
            fontsize=fs_n,
            align=0,
            color=(0, 0, 0),
        )
    doc.close()
    doc = out
    if len(doc) % 2:
        doc.new_page(width=doc[0].rect.width, height=doc[0].rect.height)
    dest.parent.mkdir(parents=True, exist_ok=True)
    doc.save(dest, garbage=3, deflate=True)
    n = len(doc)
    doc.close()
    return n


def nhom_so(s: str) -> int | None:
    t = " ".join(cell(s).split()).lower()
    for n in (1, 2, 3, 4):
        if t in {f"nhóm {n}", f"nhom {n}"}:
            return n
    return None


def scan(so_cv_filter: str, reprint: bool):
    wb = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)
    ws = wb["NHAP_HO_SO"]
    cur = {}
    jobs = []
    skip = []
    # Đếm DN KT2/KT3 theo số CV (kể cả dòng phụ kế thừa số CV) để ghi chú ngắn trên overlay.
    dem_to_theo_cv: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    want = so_cv_filter.replace(" ", "").upper()
    for n, r in enumerate(ws.iter_rows(min_row=5, values_only=True), 5):
        vals = list(r) + [None] * 20
        so = cell(vals[2])
        if so:
            cur = {
                "so": so,
                "folder": cell(vals[1]),
                "ngay": cell(vals[3]),
                "cq": cell(vals[4]),
                "tp": cell(vals[5]),
                "den": cell(vals[6]),
                "trich": cell(vals[7]),
            }
        tt = cell(vals[14])
        to_raw = cell(vals[12])
        to = chuan_hoa_to(to_raw)
        cb = cell(vals[13])
        mst = cell(vals[9])
        ten = cell(vals[10])
        if not (mst or ten or so or to or cb or tt):
            continue
        so_now = so or cur.get("so") or ""
        # Đếm mọi DN có MST/tên thuộc KT2/KT3 cùng số CV (không phụ thuộc trạng thái in).
        if so_now and (mst or ten) and to in {"KT2", "KT3"}:
            dem_to_theo_cv[so_now][to] += 1
        if want and want not in so_now.replace(" ", "").upper():
            continue
        ok_tt = tt == "Mới" or (reprint and tt == "Đang xử lý")
        if not ok_tt:
            continue
        if to != "KT1":
            if want:
                skip.append((n, so_now, mst, to or "(trống)", "không phải KT1"))
            continue
        g = nhom_so(cb)
        if g is None:
            skip.append((n, so_now, mst, to, f"cột N chưa là nhóm: {cb or '(trống)'}"))
            continue
        jobs.append(
            {
                "row": n,
                "nhom": g,
                "mst": mst,
                "ten": ten,
                "to": to,
                "tt": tt,
                "ngay_giao": cell(vals[16]),
                "cv": dict(cur),
                "ghi_chu_to": "",  # gắn sau khi quét xong
            }
        )
    wb.close()
    for j in jobs:
        so_cv = (j.get("cv") or {}).get("so") or ""
        j["ghi_chu_to"] = ghi_chu_to_khac(dem_to_theo_cv.get(so_cv, {}))
    return jobs, skip


def tb(page, rect, text, size, bold=False, align=1):
    page.insert_textbox(
        pymupdf.Rect(*rect),
        text,
        fontname="arialbd" if bold else "arial",
        fontfile=str(FONTB if bold else FONT),
        fontsize=size,
        align=align,
    )


def draw_header(page, nhom: int, y: float) -> float:
    W = page.rect.width
    tb(page, (40, y, W - 40, y + 18), "THUẾ CƠ SỞ 3 THÀNH PHỐ ĐỒNG NAI", 11, True, 1)
    tb(page, (40, y + 18, W - 40, y + 36), "TỔ KIỂM TRA 1", 11, True, 1)
    tb(page, (40, y + 42, W - 40, y + 64), "PHIẾU BÀN GIAO HỒ SƠ CUNG CẤP CÔNG AN", 14, True, 1)
    tb(page, (40, y + 70, W - 40, y + 98), nhom_label(nhom), 16, True, 1)
    tv = ", ".join(NHOM[nhom])
    tb(page, (50, y + 100, W - 50, y + 136), f"Thành viên: {tv}", 11, False, 1)
    return y + 142


def add_cv_block(page, job_group, y: float) -> float:
    W = page.rect.width
    cv = job_group[0]["cv"]
    giao = next((j["ngay_giao"] for j in job_group if j["ngay_giao"]), "")
    lines = [
        f"Số công văn: {cv.get('so') or ''}",
        f"Cơ quan ban hành: {cv.get('cq') or ''}",
        f"Ngày công văn: {cv.get('ngay') or ''}",
        f"Ngày đến: {cv.get('den') or ''}     Ngày giao: {giao or ''}",
        f"Folder: {cv.get('folder') or ''}     Số CV Thuế TP: {cv.get('tp') or ''}",
        f"Trích yếu: {cv.get('trich') or ''}",
    ]
    box_h = 118
    box = pymupdf.Rect(40, y, W - 40, y + box_h)
    page.draw_rect(box, color=(0, 0, 0), width=0.6)
    page.insert_textbox(
        pymupdf.Rect(46, y + 6, W - 46, y + box_h - 4),
        "\n".join(lines),
        fontname="arial",
        fontfile=str(FONT),
        fontsize=10,
        align=0,
    )
    y = y + box_h + 10
    # table header
    cols = [40, 70, 190, 555]
    headers = ["STT", "MST", "Tên công ty cần cung cấp"]
    h = 18
    page.draw_rect(pymupdf.Rect(40, y, W - 40, y + h), color=(0, 0, 0), width=0.6, fill=(0.92, 0.92, 0.92))
    for i, t in enumerate(headers):
        page.insert_textbox(
            pymupdf.Rect(cols[i] + 2, y + 2, cols[i + 1] - 2, y + h - 1),
            t,
            fontname="arialbd",
            fontfile=str(FONTB),
            fontsize=10,
            align=1 if i == 0 else 0,
        )
    y += h
    for i, j in enumerate(job_group, 1):
        rh = 22
        page.draw_rect(pymupdf.Rect(40, y, W - 40, y + rh), color=(0, 0, 0), width=0.4)
        vals = [str(i), j["mst"] or "", j["ten"] or ""]
        for k, t in enumerate(vals):
            page.insert_textbox(
                pymupdf.Rect(cols[k] + 2, y + 2, cols[k + 1] - 2, y + rh - 1),
                t,
                fontname="arial",
                fontfile=str(FONT),
                fontsize=10,
                align=1 if k == 0 else 0,
            )
        y += rh
    y += 8
    page.insert_textbox(
        pymupdf.Rect(40, y, W - 40, y + 28),
        f"Giao cả công văn cho nhóm. Không chia từng thành viên. Ngày in: {dt.date.today():%d/%m/%Y}.",
        fontname="arial",
        fontfile=str(FONT),
        fontsize=9,
        align=0,
    )
    return y + 32


def make_nhom_pdf(nhom: int, groups: list[list[dict]], path: Path) -> int:
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    y = draw_header(page, nhom, 36)
    page.insert_textbox(
        pymupdf.Rect(40, y, 555, y + 16),
        f"Ngày in: {dt.date.today():%d/%m/%Y}    Số công văn: {len(groups)}",
        fontname="arial",
        fontfile=str(FONT),
        fontsize=10,
        align=0,
    )
    y += 22
    for g in groups:
        if y > 680:
            page = doc.new_page(width=595, height=842)
            y = draw_header(page, nhom, 36)
        y = add_cv_block(page, g, y)
    if len(doc) % 2:
        doc.new_page(width=595, height=842)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path, garbage=3, deflate=True)
    n = len(doc)
    doc.close()
    return n


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--reprint", action="store_true")
    ap.add_argument("--so-cv", default="")
    args = ap.parse_args()
    jobs, skip = scan(args.so_cv, args.reprint)
    print("JOBS", len(jobs))
    print("SKIP", skip)
    if not jobs:
        print("NO_JOBS")
        return 1
    by_nhom_cv = defaultdict(lambda: defaultdict(list))
    rows = []
    for j in jobs:
        by_nhom_cv[j["nhom"]][j["cv"].get("so") or f"row{j['row']}"].append(j)
        rows.append(j["row"])
    OUT.mkdir(parents=True, exist_ok=True)
    DRIVE.mkdir(parents=True, exist_ok=True)
    report = []
    for nhom in sorted(by_nhom_cv):
        groups = list(by_nhom_cv[nhom].values())
        f = OUT / f"Nhom_{nhom}.pdf"
        pages = make_nhom_pdf(nhom, groups, f)
        report.append((nhom, len(groups), sum(len(g) for g in groups), pages, str(f)))
        print("NHOM_PHIEU", nhom, "cv", len(groups), "dn", sum(len(g) for g in groups), "pages", pages)
    cv_files = []
    seen = set()
    for nhom in sorted(by_nhom_cv):
        for so, group in by_nhom_cv[nhom].items():
            key = (group[0]["cv"].get("folder"), so)
            if key in seen:
                continue
            seen.add(key)
            src = find_cv_pdf(group[0]["cv"].get("folder"), so)
            if not src:
                print("MISSING_CV", so, group[0]["cv"].get("folder"))
                continue
            dest_one = OUT / f"{src.stem}-in-nhom-{nhom}.pdf"
            pages = stamp_cv(src, group, dest_one)
            cv_files.append(dest_one)
            note = next((j.get("ghi_chu_to") for j in group if j.get("ghi_chu_to")), "") or ""
            print(
                "CV_STAMP",
                dest_one,
                "pages",
                pages,
                "src",
                src,
                "note",
                note or "(không có KT2/KT3)",
            )
    if not cv_files:
        print("NO_CV_STAMP")
        print("ROWS", rows)
        print("REPORT", report)
        return 1
    tn = (
        f"Phan cong xu ly KT1 theo nhom tu dong {min(rows)} den dong {max(rows)} "
        f"ngay in {dt.date.today():%d-%m-%Y}.pdf"
    )
    dest = OUT / tn
    total = pymupdf.open()
    for f in cv_files:
        total.insert_pdf(pymupdf.open(f))
    total.save(dest, garbage=3, deflate=True)
    total.close()
    shutil.copy2(dest, DRIVE / tn)
    for f in cv_files:
        shutil.copy2(f, DRIVE / f.name)
    print("SAVED_LOCAL", dest)
    print("SAVED_DRIVE", DRIVE / tn)
    print("ROWS", rows)
    print("REPORT", report)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
