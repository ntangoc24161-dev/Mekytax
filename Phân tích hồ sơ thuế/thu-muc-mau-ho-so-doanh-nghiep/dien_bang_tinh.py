"""Điền phôi Bang tinh_PHOI_GOC.xlsx cho một hồ sơ công ty.

Cách chạy:
    python dien_bang_tinh.py "<thư mục ket-qua của công ty>"   (có cau_hinh_ho_so.json)

Nguồn và thứ tự ưu tiên:
- KQKDSXKD: tờ khai quyết toán TNDN (PL 03-1A + tờ khai chính, C3 chuyển lỗ).
  Năm không có tờ khai TNDN thì lấy BCTC (B02) và ghi vào báo cáo.
  Chỉ tiêu 51, 52, 60 không có trên tờ khai TNDN nên luôn lấy BCTC.
- GTGT: bảng Phần I sheet KQ2_Doi_chieu_GTGT của KQ2.1 (Lệnh 2) bản mới nhất.
  Năm KQ2.1 chưa có số thì bóc tờ khai 01/GTGT XML, gộp tháng thành quý.
- TINH PHAT: D7 = ngày ký BBKT trong "Danh sach kiem tra quyet toan pro";
  E (GTGT theo quý), F (TNDN theo năm) = ngày liền sau hạn nộp.
- Không bao giờ ghi vào phôi gốc: kết quả là file mới trong thư mục công ty.
"""
from __future__ import annotations

import datetime as dt
import glob
import hashlib
import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")

PHOI = Path(__file__).with_name("Bang tinh_PHOI_GOC.xlsx")
QT_PRO = Path(r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA"
              r"\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung"
              r"\Danh sach kiem tra quyet toan pro.xlsm")
TP = "TINH PHAT + CHAM NOP (C T)"
KS = "KIEM_SOAT_THOI_HIEU"

# ---------------------------------------------------------------- XML


def ln(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def first(root, name):
    for e in root.iter():
        if ln(e.tag) == name:
            return e
    return None


def txt(e) -> str:
    return (e.text or "").strip() if e is not None else ""


def num(s):
    try:
        return float(str(s).replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def ct_leaves(el, deep=True) -> dict:
    out = {}
    if el is None:
        return out
    items = el.iter() if deep else list(el)
    for c in items:
        if c is el or list(c):
            continue
        n = ln(c.tag)
        if n.startswith("ct") and txt(c):
            v = num(txt(c))
            if v is not None:
                out.setdefault(n[2:], v)
    return out


def doc_xml(path: Path):
    try:
        root = ET.parse(path).getroot()
    except (ET.ParseError, OSError):
        return None
    if first(root, "TTinTKhaiThue") is None and "HSoThueDTu" not in ln(root.tag):
        return None
    ma = txt(first(root, "maTKhai"))
    ten = txt(first(root, "tenTKhai")).upper()
    pl_old, pl_new = first(root, "PL03_1A_TNDN"), first(root, "PLuc_03_1A_TNDN")
    if pl_old is not None or pl_new is not None or ma == "892" or ("TNDN" in ten and "03" in ten):
        kind = "tndn"
    elif ma == "842" or "01/GTGT" in ten:
        kind = "gtgt"
    elif first(root, "PL_KQHDSXKD") is not None or first(root, "SoCuoiNam") is not None:
        kind = "bctc"
    else:
        return None
    ky_el = first(root, "KyKKhaiThue")
    rec = {
        "kind": kind, "file": path.name, "ma": ma, "ten": ten,
        "kieu_ky": txt(first(ky_el, "kieuKy")) if ky_el is not None else "",
        "ky": txt(first(ky_el, "kyKKhai")) if ky_el is not None else "",
        "tu": txt(first(ky_el, "kyKKhaiTuNgay")) if ky_el is not None else "",
        "den": txt(first(ky_el, "kyKKhaiDenNgay")) if ky_el is not None else "",
        "loai": txt(first(root, "loaiTKhai")) or "C",
        "so_lan": int(num(txt(first(root, "soLan"))) or 0),
        "ngay_lap": txt(first(root, "ngayLapTKhai")),
        "mst": txt(first(first(root, "NNT"), "mst")) if first(root, "NNT") is not None else "",
    }
    rec["nam"] = _nam(rec)
    if kind == "tndn":
        rec["form"] = "cu" if pl_old is not None else "moi"
        rec["pl"] = ct_leaves(pl_old if pl_old is not None else pl_new)
        rec["chinh"] = ct_leaves(first(root, "CTieuTKhaiChinh"), deep=False)
    elif kind == "gtgt":
        rec["ct"] = ct_leaves(first(root, "CTieuTKhaiChinh"))
        rec["thang"], rec["quy"] = _ky_gtgt(rec)
    else:
        kq = first(root, "PL_KQHDSXKD")
        nn = first(kq, "NamNay") if kq is not None else None
        rec["kq"] = ct_leaves(nn if nn is not None else kq)
    return rec


def _nam(rec) -> int:
    for s in (rec["ky"], rec["den"], rec["tu"]):
        m = re.search(r"(19|20)\d\d", s or "")
        if m:
            return int(m.group(0))
    return 0


def _ky_gtgt(rec):
    """Trả (tháng, quý) của kỳ; tháng = None nếu khai theo quý."""
    ky, kieu = rec["ky"], rec["kieu_ky"].upper()
    m = re.match(r"\s*(\d{1,2})\s*/\s*\d{4}", ky)
    if kieu == "Q" or ky.upper().startswith("Q"):
        q = int(re.search(r"\d", ky).group(0)) if m is None else int(m.group(1))
        return None, q
    if m:
        t = int(m.group(1))
        return t, (t - 1) // 3 + 1
    t = dt.datetime.strptime(rec["tu"], "%d/%m/%Y").month if rec["tu"] else 1
    return t, (t - 1) // 3 + 1


def ban_hieu_luc(recs, key):
    """Mỗi kỳ chọn một tờ khai: bổ sung lần cao nhất, nếu không có thì chính thức nộp sau cùng."""
    best = {}
    for r in recs:
        k = key(r)
        rank = (r["loai"].upper() == "B", r["so_lan"], _ngay(r["ngay_lap"]), r["file"])
        if k not in best or rank > best[k][0]:
            best[k] = (rank, r)
    return {k: v[1] for k, v in best.items()}


def _ngay(s):
    for f in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(s[:10], f)
        except (ValueError, TypeError):
            pass
    return dt.datetime(1900, 1, 1)


# ---------------------------------------------------------------- hạn nộp

TET = {  # nghỉ Tết âm lịch (khu vực công), cần đối chiếu thông báo chính thức
    2014: ("2014-01-29", "2014-02-04"), 2015: ("2015-02-14", "2015-02-22"),
    2016: ("2016-02-06", "2016-02-14"), 2017: ("2017-01-26", "2017-02-01"),
    2018: ("2018-02-14", "2018-02-20"), 2019: ("2019-02-02", "2019-02-10"),
    2020: ("2020-01-23", "2020-01-29"), 2021: ("2021-02-10", "2021-02-16"),
    2022: ("2022-01-29", "2022-02-06"), 2023: ("2023-01-20", "2023-01-26"),
    2024: ("2024-02-08", "2024-02-14"), 2025: ("2025-01-25", "2025-02-02"),
    2026: ("2026-02-14", "2026-02-22"),
}
GIO_TO = {2015: "04-28", 2016: "04-16", 2017: "04-06", 2018: "04-25", 2019: "04-14",
          2020: "04-02", 2021: "04-21", 2022: "04-10", 2023: "04-29", 2024: "04-18",
          2025: "04-07", 2026: "04-26"}


def ngay_nghi(d: dt.date) -> bool:
    if d.weekday() >= 5 or (d.month, d.day) in ((1, 1), (4, 30), (5, 1), (9, 2)):
        return True
    if d.year in GIO_TO and d.strftime("%m-%d") == GIO_TO[d.year]:
        return True
    if d.year in TET:
        a, b = (dt.date.fromisoformat(x) for x in TET[d.year])
        return a <= d <= b
    return False


def bat_dau_cham_nop(han: dt.date) -> dt.date:
    while ngay_nghi(han):
        han += dt.timedelta(days=1)
    return han + dt.timedelta(days=1)


def cuoi_thang(y, m) -> dt.date:
    return (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1))


def han_gtgt_quy(y, q) -> dt.date:
    m, yy = q * 3 + 1, y
    if m > 12:
        m, yy = 1, y + 1
    if (y, q) >= (2020, 2):          # Luật QLT 38/2019: ngày cuối tháng đầu quý sau
        return cuoi_thang(yy, m)
    return dt.date(yy, m, 30)        # trước đó: ngày thứ 30 của quý sau


def han_gtgt_thang(y, t) -> dt.date:
    return dt.date(y + (t == 12), t % 12 + 1, 20)


def han_tndn(y) -> dt.date:
    if y >= 2020:
        return cuoi_thang(y + 1, 3)
    return dt.date(y + 1, 1, 1) + dt.timedelta(days=89)   # ngày thứ 90


# ---------------------------------------------------------------- ánh xạ KQKD

PL_MOI = {"01": "04", "02": "06", "11": "13", "21": "10", "22": "16", "23": "17", "25": "14",
          "26": "15", "30": "18", "31": "19", "32": "20", "40": "21", "50": "22"}
PL_CU = {"01": "01", "02": "03", "11": "10", "21": "08", "22": "13", "23": "14", "25": "11",
         "26": "12", "30": "15", "31": "16", "32": "17", "40": "18", "50": "19"}
CHI_BCTC = ("51", "52", "60")
BCTC_MA = ("01", "02", "10", "11", "21", "22", "23", "25", "26", "30", "31", "32", "40",
           "50", "51", "52", "60")
GTGT_COT = {"B": ("26",), "C": ("29",), "D": ("30",), "E": ("32", "32a"), "I": ("33", "33a"),
            "K": ("23",), "L": ("25",), "M": ("37",), "N": ("38",), "O": ("39", "39a"), "P": ("42",)}
GTGT_NHAP = ["B", "C", "D", "E", "I", "K", "L", "M", "N", "O", "P"]


def kqkd_tu_tndn(r):
    pl, ch = r["pl"], r["chinh"]
    mp = PL_CU if r["form"] == "cu" else PL_MOI
    out = {k: pl.get(v, 0.0) for k, v in mp.items()}
    out["10"] = out["01"] - out["02"]
    canh_bao = []
    if abs(out["10"] - out["11"] + out["21"] - out["22"] - out["25"] - out["26"] - out["30"]) > 1:
        canh_bao.append("PL 03-1A: LN thuần không khớp DT thuần - GV + DTTC - CPTC - CPBH - QLDN")
    if abs(out["30"] + out["40"] - out["50"]) > 1:
        canh_bao.append("PL 03-1A: tổng LN trước thuế khác LN thuần + LN khác")
    a1 = ch.get("A1", out["50"])
    tang, giam, tong = (ch.get("B1", 0.0), ch.get("B7", 0.0), ch.get("B12")) if r["form"] == "cu" \
        else (ch.get("B1", 0.0), ch.get("B8", 0.0), ch.get("B13"))
    if tong is not None and abs(a1 + tang - giam - tong) <= 1:
        out["70"], out["71"] = tang, giam
    else:
        canh_bao.append("Không tách được điều chỉnh tăng/giảm (70, 71): để trống, nhập tay")
    out["C3"] = ch.get("C3", 0.0)
    return out, canh_bao


def kqkd_tu_bctc(kq):
    out = {m: kq[m] for m in BCTC_MA if m in kq}
    if "26" not in out and "24" in kq:          # TT133: 24 = chi phí quản lý kinh doanh
        out["26"] = kq["24"]
    return out


# ---------------------------------------------------------------- nguồn phụ


def qt_pro(mst: str):
    if not QT_PRO.exists():
        return None, f"Không thấy file {QT_PRO.name}"
    wb = openpyxl.load_workbook(QT_PRO, read_only=True, data_only=True)
    for s in ("01_DA_BAN_HANH", "02_DANG_THUC_HIEN"):
        if s not in wb.sheetnames:
            continue
        rows = list(wb[s].iter_rows(values_only=True))
        keys = list(rows[0])
        for r in rows[1:]:
            if r and len(r) > 3 and str(r[3] or "").strip().split(".")[0] == mst:
                return dict(zip(keys, r)) | {"_sheet": s}, ""
    return None, f"MST {mst} chưa có trong danh sách kiểm tra quyết toán pro"


def kq2_moi_nhat(thu_muc: Path):
    def ver(p):
        m = re.search(r"_v(\d+)\.xlsx$", p.name)
        return int(m.group(1)) if m else 0
    ds = sorted(thu_muc.glob("KQ2.1_*.xlsx"), key=ver)
    return ds[-1] if ds else None


def doc_kq2(path: Path):
    """{năm: {"rows": {i: {cột: số}}, "R": số đầu kỳ hoặc None}} từ Phần I."""
    ws = openpyxl.load_workbook(path, data_only=False)["KQ2_Doi_chieu_GTGT"]
    out = {}
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and a.startswith("PHẦN II"):
            break
        m = re.fullmatch(r"Năm (\d{4})", str(a or "").strip())
        if not m:
            continue
        y, rows = int(m.group(1)), {}
        for i in range(1, 13):
            vals = {c: ws[f"{c}{r + i}"].value for c in GTGT_NHAP}
            vals = {c: v for c, v in vals.items() if isinstance(v, (int, float))}
            if vals:
                rows[i] = vals
        rv = ws[f"R{r}"].value
        out[y] = {"rows": rows, "R": rv if isinstance(rv, (int, float)) else None}
    return out


# ---------------------------------------------------------------- chính


def main(thu_muc_kq: str):
    kq_dir = Path(thu_muc_kq).resolve()
    cfg = json.loads((kq_dir / "cau_hinh_ho_so.json").read_text(encoding="utf-8"))
    mst, ten, ky = str(cfg["mst"]), cfg["ten"], sorted(cfg["ky"])
    goc = Path(cfg["thu_muc_ho_so"])
    bc = [f"# Báo cáo điền Bang tinh - {ten} ({mst})", "",
          f"Ngày chạy: {dt.date.today():%d/%m/%Y}. Kỳ kiểm tra: {ky[0]}-{ky[-1]}.", ""]

    # 1. Quét XML, bỏ tệp trùng nội dung
    seen, recs = set(), []
    pattern = str(goc / cfg["nguon"]["to_khai_xml"]).replace("*.xml", "*")
    for f in sorted(glob.glob(pattern)):
        p = Path(f)
        if not p.is_file() or not p.name.lower().endswith(".xml"):
            continue
        h = hashlib.sha256(p.read_bytes()).hexdigest()
        if h in seen:
            continue
        seen.add(h)
        r = doc_xml(p)
        if r and (not r["mst"] or r["mst"].startswith(mst)):
            recs.append(r)
    tndn = ban_hieu_luc([r for r in recs if r["kind"] == "tndn"], lambda r: r["nam"])
    bctc = ban_hieu_luc([r for r in recs if r["kind"] == "bctc"], lambda r: r["nam"])
    gtgt = ban_hieu_luc([r for r in recs if r["kind"] == "gtgt"],
                        lambda r: (r["nam"], r["thang"] or 0, r["quy"]))
    bc.append(f"Đã đọc {len(recs)} tờ khai XML (TNDN {len(tndn)} năm, BCTC {len(bctc)} năm, "
              f"GTGT {len(gtgt)} kỳ hiệu lực).")

    nam_goc = ky[-1] - 11
    wb = openpyxl.load_workbook(PHOI)
    wb["NAM_GOC"]["B3"] = nam_goc

    # 2. Định danh
    qt, qt_loi = qt_pro(mst)
    c = wb["CDKT"]
    c["F5"] = f"Từ năm {ky[0]} đến năm {ky[-1]}"
    c["F6"] = mst
    c["F7"] = ten
    c["F8"] = (qt or {}).get("Ten_CQT") or wb["NAM_GOC"]["B9"].value

    # 3. KQKDSXKD
    ws = wb["KQKDSXKD"]
    hang = {str(ws.cell(r, 6).value).strip(): r for r in range(12, 32) if ws.cell(r, 6).value}
    bc += ["", "## 1. KQKDSXKD", ""]
    nam_kqkd = sorted(y for y in set(tndn) | set(bctc) if 0 <= y - nam_goc <= 12)
    kt_dt = []
    for y in nam_kqkd:
        col = 8 + (y - nam_goc)
        kq_bctc = kqkd_tu_bctc(bctc[y]["kq"]) if y in bctc else {}
        if y in tndn:
            data, cb = kqkd_tu_tndn(tndn[y])
            nguon = f"tờ khai TNDN ({tndn[y]['file']})"
            them = [m for m in CHI_BCTC if m in kq_bctc]
            for m in them:
                data[m] = kq_bctc[m]
            if them:
                nguon += f"; {', '.join(them)} lấy BCTC"
                if "60" in data and abs(data["50"] - data.get("51", 0) - data.get("52", 0)
                                        - data["60"]) > 1000:   # bỏ qua lệch làm tròn
                    cb.append(f"60 theo BCTC ({data['60']:,.0f}) khác 50-51-52 theo tờ khai "
                              f"({data['50'] - data.get('51', 0) - data.get('52', 0):,.0f}): "
                              "BCTC chưa điều chỉnh theo tờ khai")
            else:
                cb.append("Không đọc được BCTC năm này: chỉ tiêu 51, 52, 60 để trống")
            ws.cell(65, col).value = data.pop("C3")
        elif kq_bctc:
            data, cb = kq_bctc, ["KHÔNG có tờ khai TNDN: lấy toàn bộ từ BCTC"]
            nguon = f"BCTC ({bctc[y]['file']})"
        else:
            continue
        for m, v in data.items():
            if m in hang:
                ws.cell(hang[m], col).value = v
        # kiểm tra 01 - 02 = 10
        dt_thuan = data.get("01", 0) - data.get("02", 0)
        if "10" in data and abs(dt_thuan - data["10"]) > 1:
            kt_dt.append(f"{y}: 01-02 = {dt_thuan:,.0f} khác chỉ tiêu 10 = {data['10']:,.0f}")
        if kq_bctc.get("10") is not None and y in tndn and abs(dt_thuan - kq_bctc["10"]) > 1:
            kt_dt.append(f"{y}: DT thuần tờ khai TNDN {dt_thuan:,.0f} khác BCTC "
                         f"{kq_bctc['10']:,.0f} (lệch {dt_thuan - kq_bctc['10']:,.0f})")
        bc.append(f"- {y}: {nguon}." + ("" if not cb else " " + "; ".join(cb) + "."))

    # 4. GTGT
    g = wb["GTGT"]
    kq2 = kq2_moi_nhat(kq_dir)
    kq2_data = doc_kq2(kq2) if kq2 else {}
    bc += ["", "## 2. GTGT", "",
           f"Nguồn chính: {kq2.name if kq2 else 'KHÔNG có KQ2.1 (Lệnh 2)'}.", ""]
    quy_co_so = {}
    nam_dau = None
    for off in range(2, 12):
        y, th = nam_goc + off, 8 + 14 * (off - 2)
        blk = kq2_data.get(y)
        if blk and blk["rows"]:
            for i, vals in blk["rows"].items():
                for col, v in vals.items():
                    g[f"{col}{th + i}"] = v
            if nam_dau is None:
                nam_dau = y
                if blk["R"] is not None:
                    g[f"R{th}"] = blk["R"]
            quy_co_so[y] = {i for i in blk["rows"] if i <= 4}
            bc.append(f"- {y}: lấy KQ2.1 ({len(blk['rows'])} dòng kỳ).")
            continue
        ky_y = {k: r for k, r in gtgt.items() if k[0] == y}
        if not ky_y:
            continue
        quy = {}
        for (_, t, q), r in sorted(ky_y.items()):
            d = quy.setdefault(q, {c: 0.0 for c in GTGT_NHAP} | {"_thang": set(), "_dau": None})
            for col, cts in GTGT_COT.items():
                d[col] += sum(r["ct"].get(x, 0.0) for x in cts)
            if t:
                d["_thang"].add(t)
            if d["_dau"] is None:
                d["_dau"] = r["ct"].get("22", 0.0)
        for q, d in quy.items():
            for col in GTGT_NHAP:
                g[f"{col}{th + q}"] = d[col]
        if nam_dau is None:
            nam_dau = y
            g[f"R{th}"] = quy[min(quy)]["_dau"]
        quy_co_so[y] = set(quy)
        thang = sorted(t for d in quy.values() for t in d["_thang"])
        bc.append(f"- {y}: KQ2.1 chưa có, bóc {len(ky_y)} tờ khai 01/GTGT XML"
                  + (f" (khai tháng {len(thang)} tháng, đã gộp thành quý)." if thang else " (khai quý)."))

    # 5. TINH PHAT: ngày lập biên bản, ngày bắt đầu tính chậm nộp
    t = wb[TP]
    bc += ["", "## 3. Ngày lập biên bản và ngày bắt đầu tính chậm nộp", ""]
    ngay_bb = (qt or {}).get("Ngay_ky_BBKT")
    if isinstance(ngay_bb, dt.datetime):
        t["D7"] = ngay_bb
        t["D7"].number_format = "dd/mm/yyyy"
        bc.append(f"- D7 ngày lập biên bản: {ngay_bb:%d/%m/%Y} (danh sách QT pro, sheet {qt['_sheet']}).")
    else:
        bc.append(f"- D7 ngày lập biên bản: CHƯA CÓ ({qt_loi or 'ô Ngày ký BBKT đang trống'}). "
                  "Nhập tay D7, các dòng khác tự nối theo.")
    ngay_qd = (qt or {}).get("Ngay_QDXPHC")
    k = wb[KS]
    for y in ky:
        off = y - nam_goc
        if not 0 <= off <= 11:
            continue
        h = 7 + 5 * off
        t[f"F{h}"] = bat_dau_cham_nop(han_tndn(y))
        t[f"F{h}"].number_format = "dd/mm/yyyy"
        if isinstance(ngay_qd, dt.datetime):
            k[f"C{h}"] = ngay_qd
            k[f"C{h}"].number_format = "dd/mm/yyyy"
        for q in range(1, 5):
            thang = sorted(tt for (yy, tt, qq) in gtgt if yy == y and qq == q and tt)
            han = han_gtgt_thang(y, thang[-1]) if thang else han_gtgt_quy(y, q)
            t[f"E{h + q}"] = bat_dau_cham_nop(han)
            t[f"E{h + q}"].number_format = "dd/mm/yyyy"
    bc += ["- F (TNDN): ngày liền sau hạn nộp quyết toán (từ 2020: ngày cuối tháng 3 năm sau; "
           "trước 2020: ngày thứ 90).",
           "- E (GTGT): khai quý thì ngày liền sau hạn nộp quý; khai tháng thì lấy hạn của "
           "tháng cuối quý (ngày 20 tháng sau). Kỳ khai tháng có truy thu nên kiểm lại theo từng tháng.",
           "- Hạn rơi vào thứ Bảy, Chủ nhật, lễ, Tết thì lùi sang ngày làm việc kế tiếp. Lịch Tết "
           "trong script tự lập, chưa tính ngày nghỉ bù: cần đối chiếu."]
    if isinstance(ngay_qd, dt.datetime):
        bc.append(f"- KIEM_SOAT cột C (ngày QĐ phạt): {ngay_qd:%d/%m/%Y} từ danh sách QT pro.")

    # 6. Kiểm tra sau điền
    bc += ["", "## 4. Kiểm tra sau điền", ""]
    bc.append("- Doanh thu thuần 01-02 = 10: " + ("khớp mọi năm." if not kt_dt else ""))
    bc += [f"  - {x}" for x in kt_dt]
    bc.append("- TINH PHAT cột R (đối chiếu GTGT, nên = 0): công thức có sẵn; chỉ có nghĩa sau khi "
              "nhập truy thu GTGT theo quý (cột C). Mở file trong Excel để xem.")
    r69 = [k.cell(69, c).value for c in range(1, 19) if isinstance(k.cell(69, c).value, str)
           and k.cell(69, c).value.startswith("=")]
    bc.append(f"- KIEM_SOAT dòng 69: {len(r69)} ô công thức đối chiếu còn nguyên; công tắc C3 = "
              f"{k['C3'].value}, nên dòng 69 phải = 0 khi mở bằng Excel.")
    thieu = []
    for y in ky:
        if y not in tndn:
            thieu.append(f"{y}: thiếu tờ khai quyết toán TNDN")
        if y not in bctc:
            thieu.append(f"{y}: thiếu BCTC")
        q_co = quy_co_so.get(y, set())
        q_thieu = [f"Q{q}" for q in range(1, 5) if q not in q_co]
        if q_thieu:
            thieu.append(f"{y}: thiếu số GTGT {', '.join(q_thieu)}")
    bc += ["", "## 5. Kỳ còn thiếu tờ khai", ""] + ([f"- {x}" for x in thieu] or ["- Không thiếu."])

    # 7. Lưu file mới, không đụng phôi
    ten_tep = f"Bang_tinh_{mst}_{ky[0]}-{ky[-1]}"
    v = 1
    while (kq_dir / f"{ten_tep}_v{v}.xlsx").exists():
        v += 1
    out = kq_dir / f"{ten_tep}_v{v}.xlsx"
    wb.save(out)
    (kq_dir / f"{ten_tep}_v{v}_bao_cao_dien.md").write_text("\n".join(bc) + "\n", encoding="utf-8")
    print("\n".join(bc))
    print(f"\nĐã lưu: {out}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
