"""So các lần nộp của cùng một tờ khai (chính thức, bổ sung, nộp lại BCTC) theo cau_hinh_ho_so.json.

    python so_lan_nop.py <cau_hinh_ho_so.json> [--ver v1] [--moc YYYY-MM-DD]

Đọc mọi tệp XML trong thư mục tờ khai (mẫu `nguon.to_khai_xml` và các tệp BCTC trong `nguon.bctc`), gom theo
loại tờ khai và kỳ, xếp theo ngày lập, so từng chỉ tiêu giữa hai lần liền nhau và giữa lần đầu với lần cuối.
`--moc` là ngày công bố kế hoạch hoặc thông báo kiểm tra: lần nộp từ ngày đó trở đi được đánh dấu.
Chỉ đọc nguồn. Ghi So_sanh_lan_nop_<MST>_<kỳ>_<ver>.xlsx vào thư mục kết quả; tệp đã có thì dừng.
"""
import argparse
import datetime as dt
import hashlib
import json
import re
import sys
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

LOAI = {"01": "GTGT", "842": "GTGT", "03": "TNDN", "892": "TNDN", "683": "BCTC", "402": "BCTC",
        "953": "TNCN năm", "395": "TNCN năm", "394": "TNCN quý", "864": "TNCN quý", "470": "Cho thuê tài sản"}
BO_QUA = {"NamTruoc", "SoDauNam", "SoDuDauKy", "ThuyetMinh", "Signature", "TTinChung"}
PHAN = {"CTieuTKhaiChinh": "Tờ khai", "CTieuTKhaiChinh/SoCuoiNam": "CĐKT cuối năm",
        "PLuc/PL_KQHDSXKD/NamNay": "KQKD năm nay", "PLuc/PL_LCTTTT/NamNay": "LCTT năm nay",
        "PLuc/PLuc_03_1A_TNDN": "PL 03-1A", "PLuc/PL_CDTK/SoPhatSinhTrongKy/No": "CĐTK phát sinh Nợ",
        "PLuc/PL_CDTK/SoPhatSinhTrongKy/Co": "CĐTK phát sinh Có", "PLuc/PL_CDTK/SoDuCuoiKy/No": "CĐTK dư cuối Nợ",
        "PLuc/PL_CDTK/SoDuCuoiKy/Co": "CĐTK dư cuối Có"}
TEN = {
    "GTGT": {"21": "Không phát sinh", "22": "Thuế còn được khấu trừ kỳ trước", "23": "Giá trị HHDV mua vào",
             "24": "Thuế GTGT mua vào", "25": "Thuế GTGT được khấu trừ", "26": "HHDV bán ra không chịu thuế",
             "29": "Bán ra thuế suất 0%", "30": "Bán ra thuế suất 5%", "31": "Thuế bán ra 5%",
             "32": "Bán ra thuế suất 10%", "33": "Thuế bán ra 10%", "34": "Tổng doanh thu bán ra",
             "35": "Tổng thuế bán ra", "36": "Thuế phát sinh trong kỳ", "37": "Điều chỉnh giảm",
             "38": "Điều chỉnh tăng", "40a": "Thuế phải nộp của hoạt động SXKD", "40": "Thuế GTGT còn phải nộp",
             "41": "Thuế chưa khấu trừ hết", "43": "Thuế còn được khấu trừ chuyển kỳ sau"},
    "TNDN": {"A1": "Lợi nhuận kế toán trước thuế", "B1": "Điều chỉnh tăng", "B13": "Điều chỉnh giảm",
             "C1": "Thu nhập chịu thuế", "C4": "Thu nhập tính thuế", "C9": "Thuế TNDN phát sinh",
             "PL 03-1A/04": "Doanh thu bán hàng", "PL 03-1A/12": "Chi phí SXKD", "PL 03-1A/13": "Giá vốn",
             "PL 03-1A/15": "Chi phí QLDN", "PL 03-1A/18": "Lợi nhuận thuần"},
    "BCTC": {"KQKD năm nay/01": "Doanh thu bán hàng", "KQKD năm nay/02": "Giảm trừ doanh thu",
             "KQKD năm nay/10": "Doanh thu thuần", "KQKD năm nay/11": "Giá vốn hàng bán",
             "KQKD năm nay/20": "Lợi nhuận gộp", "KQKD năm nay/21": "Doanh thu tài chính",
             "KQKD năm nay/22": "Chi phí tài chính", "KQKD năm nay/24": "Chi phí quản lý kinh doanh",
             "KQKD năm nay/30": "Lợi nhuận thuần", "KQKD năm nay/31": "Thu nhập khác",
             "KQKD năm nay/32": "Chi phí khác", "KQKD năm nay/50": "Lợi nhuận trước thuế",
             "KQKD năm nay/51": "Chi phí thuế TNDN", "KQKD năm nay/60": "Lợi nhuận sau thuế"},
}
CHINH = {"GTGT": ["Tờ khai/23", "Tờ khai/24", "Tờ khai/25", "Tờ khai/34", "Tờ khai/35", "Tờ khai/40", "Tờ khai/43"],
         "TNDN": ["Tờ khai/A1", "Tờ khai/C1", "Tờ khai/C4", "Tờ khai/C9", "PL 03-1A/04", "PL 03-1A/13"],
         "BCTC": ["KQKD năm nay/01", "KQKD năm nay/11", "KQKD năm nay/24", "KQKD năm nay/50", "KQKD năm nay/51"]}


def ln(tag):
    return tag.split("}", 1)[-1] if tag else ""


def so(t):
    t = (t or "").replace(",", "").strip()
    try:
        return float(t)
    except ValueError:
        return None


def ngay(t):
    t = (t or "").strip()[:10]
    for f in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(t, f).date()
        except ValueError:
            pass
    return None


def doc(p):
    """Một lần nộp: thông tin chung + {phần/mã: giá trị}. None nếu không phải tờ khai thuế."""
    try:
        root = ET.parse(p).getroot()
    except (ET.ParseError, OSError):
        return None
    tt = {}
    for e in root.iter():
        n = ln(e.tag)
        if n in ("maTKhai", "kyKKhai", "kieuKy", "loaiTKhai", "soLan", "ngayLapTKhai", "mst") and n not in tt:
            tt[n] = (e.text or "").strip()
    loai = LOAI.get(tt.get("maTKhai"))
    if not loai:
        return None
    ct, dem = {}, defaultdict(int)

    def di(e, duong):
        con = list(e)
        n = ln(e.tag)
        if n in BO_QUA:
            return
        if not con:
            if n.startswith("ct") and n[2:3].isalnum():
                v = so(e.text)
                if v is not None:
                    phan = PHAN.get("/".join(duong), "/".join(duong))
                    k = f"{phan}/{n[2:]}"
                    dem[k] += 1
                    ct[k if dem[k] == 1 else f"{k}#{dem[k]}"] = v
            return
        for c in con:
            di(c, duong + [n] if n not in ("HSoKhaiThue", "HSoThueDTu") else duong)

    for c in root:
        di(c, [])
    ky = tt.get("kyKKhai", "")
    if loai in ("GTGT", "TNCN quý", "Cho thuê tài sản") and "/" in ky:
        q, y = ky.split("/", 1)
        ky = f"T{int(q):02d}/{y}" if tt.get("kieuKy") == "M" or int(q) > 4 else f"Q{q}/{y}"
    vet = hashlib.sha256(json.dumps(sorted(ct.items())).encode()).hexdigest()
    return dict(loai=loai, ma=tt.get("maTKhai"), ky=ky, lan=tt.get("loaiTKhai", "C"), so_lan=int(so(tt.get("soLan")) or 0),
                ngay=ngay(tt.get("ngayLapTKhai")), mst=tt.get("mst", ""), ct=ct, tep=p.name, vet=vet)


def tim_tep(goc, cfg):
    mau = [cfg["nguon"].get("to_khai_xml")] if cfg["nguon"].get("to_khai_xml") else []
    b = cfg["nguon"].get("bctc")
    mau += list(b.values()) if isinstance(b, dict) else ([b] if b else [])
    thu_muc = {(goc / m).parent for m in mau if m}
    ra = set()
    for d in thu_muc:
        for ds in goc.glob(str(d.relative_to(goc))):
            ra.update(x for x in ds.iterdir() if x.is_file() and x.suffix.lower() == ".xml")
    return sorted(ra)


def ten_ct(loai, k):
    k0 = k.split("#")[0]
    return TEN.get(loai, {}).get(k0) or TEN.get(loai, {}).get(k0.split("/", 1)[-1] if k0.startswith("Tờ khai/") else k0, "")


def lap(cfg, goc, moc=None):
    lan_nop, trung, khac_mst = defaultdict(list), [], []
    for p in tim_tep(goc, cfg):
        x = doc(p)
        if not x:
            continue
        if x["mst"] and x["mst"][:10] != cfg["mst"][:10]:
            khac_mst.append(p.name)
            continue
        ds = lan_nop[(x["loai"], x["ky"])]
        cu = next((y for y in ds if y["vet"] == x["vet"] and y["ngay"] == x["ngay"]), None)
        if cu:
            trung.append((x["tep"], cu["tep"]))
            continue
        ds.append(x)
    nam = {int(y) for y in cfg["ky"]}
    tong, chi = [], []
    for (loai, ky), ds in sorted(lan_nop.items()):
        y = re.findall(r"(\d{4})", ky)
        if y and int(y[-1]) not in nam:
            continue
        ds.sort(key=lambda x: (x["ngay"] or dt.date.min, x["so_lan"], x["lan"] != "C", x["tep"]))
        for a, b in zip(ds, ds[1:]):
            for k in sorted(set(a["ct"]) | set(b["ct"])):
                va, vb = a["ct"].get(k), b["ct"].get(k)
                if (va or 0) != (vb or 0):
                    chi.append((loai, ky, f"{a['ngay']:%d/%m/%Y}" if a["ngay"] else "", f"{b['ngay']:%d/%m/%Y}" if b["ngay"] else "",
                                b["lan"] + str(b["so_lan"]), k.split("/")[0] if "/" in k else "", k.split("/", 1)[-1], ten_ct(loai, k),
                                va, vb, (vb or 0) - (va or 0), b["tep"], bool(moc and b["ngay"] and b["ngay"] >= moc)))
        dau, cuoi = ds[0], ds[-1]
        doi = [k for k in set(dau["ct"]) | set(cuoi["ct"]) if (dau["ct"].get(k) or 0) != (cuoi["ct"].get(k) or 0)]
        tom = []
        for k in CHINH.get(loai, []):
            a, b = dau["ct"].get(k), cuoi["ct"].get(k)
            if (a or 0) != (b or 0):
                tom.append(f"{ten_ct(loai, k) or k}: {a or 0:,.0f} → {b or 0:,.0f} ({(b or 0) - (a or 0):+,.0f})".replace(",", "."))
        sau_moc = [x for x in ds[1:] if moc and x["ngay"] and x["ngay"] >= moc]
        tong.append((loai, ky, len(ds), f"{dau['ngay']:%d/%m/%Y}" if dau["ngay"] else "", dau["tep"],
                     f"{cuoi['ngay']:%d/%m/%Y}" if cuoi["ngay"] else "", cuoi["tep"], len(doi),
                     "; ".join(tom) if tom else ("" if len(ds) == 1 else "Không đổi chỉ tiêu chính" if loai in CHINH and not doi
                                                 else "Xem sheet Chi_tiet_thay_doi" if doi else "Không đổi chỉ tiêu nào"),
                     "Có" if sau_moc else "", "Mẫu khác nhau giữa các lần" if len({x["ma"] for x in ds}) > 1 else ""))
    return tong, chi, trung, khac_mst


def ghi(cfg, tong, chi, trung, khac_mst, out, moc):
    f = Font(name="Times New Roman", size=10)
    fd = Font(name="Times New Roman", size=10, bold=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tong_hop"
    ws.append([f"SO SÁNH CÁC LẦN NỘP TỜ KHAI, BCTC - {cfg.get('ten', '')} - MST {cfg['mst']}"])
    ws.append([f"Mốc kiểm tra: {moc:%d/%m/%Y}" if moc else "Chưa nhập mốc kiểm tra (--moc): cột 'Nộp lại từ mốc' để trống."])
    ws.append(["Loại", "Kỳ", "Số lần nộp", "Ngày lần đầu", "Tệp lần đầu", "Ngày lần cuối", "Tệp lần cuối",
               "Số chỉ tiêu khác (đầu so cuối)", "Chỉ tiêu chính: lần đầu → lần cuối", "Nộp lại từ mốc", "Ghi chú"])
    vang = PatternFill("solid", fgColor="FFF2CC")
    for r in tong:
        ws.append(list(r))
        if r[2] > 1 and r[7]:
            for c in ws[ws.max_row]:
                c.fill = vang
    ws2 = wb.create_sheet("Chi_tiet_thay_doi")
    ws2.append(["Loại", "Kỳ", "Ngày lần trước", "Ngày lần sau", "Lần sau (C/B + số)", "Phần", "Mã chỉ tiêu", "Tên chỉ tiêu",
                "Giá trị lần trước", "Giá trị lần sau", "Chênh lệch", "Tệp lần sau", "Từ mốc"])
    for r in chi:
        ws2.append([*r[:12], "Có" if r[12] else ""])
    ws3 = wb.create_sheet("Tep_bo_qua")
    ws3.append(["Tệp", "Lý do"])
    for a, b in trung:
        ws3.append([a, f"Trùng nội dung với {b}"])
    for a in khac_mst:
        ws3.append([a, "MST khác hồ sơ"])
    for w, cot in ((ws, (10, 10, 8, 12, 34, 12, 34, 12, 80, 10, 22)), (ws2, (10, 10, 12, 12, 10, 18, 10, 30, 16, 16, 16, 34, 8)),
                   (ws3, (50, 50))):
        for i, c in enumerate(cot, 1):
            w.column_dimensions[get_column_letter(i)].width = c
        for row in w.iter_rows():
            for c in row:
                c.font = f
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if isinstance(c.value, float):
                    c.number_format = "#,##0"
        for c in w[1 if w is not ws else 3]:
            c.font = fd
        w.freeze_panes = "A4" if w is ws else "A2"
    ws["A1"].font = Font(name="Times New Roman", size=13, bold=True)
    wb.save(out)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("cau_hinh")
    ap.add_argument("--ver", default="v1")
    ap.add_argument("--moc")
    a = ap.parse_args(argv)
    p = Path(a.cau_hinh).resolve()
    cfg = json.loads(p.read_text(encoding="utf-8"))
    kq = Path(cfg.get("thu_muc_ket_qua", "."))
    kq = kq if kq.is_absolute() else (p.parent / kq).resolve()
    ky = f"{min(cfg['ky'])}-{max(cfg['ky'])}"
    out = kq / f"So_sanh_lan_nop_{cfg['mst']}_{ky}_{a.ver}.xlsx"
    if out.exists():
        raise SystemExit(f"Đã có {out.name}: đổi --ver")
    moc = ngay(a.moc or cfg.get("moc_kiem_tra", ""))
    tong, chi, trung, khac = lap(cfg, Path(cfg["thu_muc_ho_so"]), moc)
    ghi(cfg, tong, chi, trung, khac, out, moc)
    nhieu = [r for r in tong if r[2] > 1]
    print(f"{len(tong)} tờ khai theo kỳ; {len(nhieu)} kỳ nộp nhiều lần; {len(chi)} chỉ tiêu thay đổi; bỏ {len(trung)} tệp trùng, {len(khac)} tệp khác MST")
    for r in nhieu:
        print(" |", r[0], r[1], f"{r[2]} lần", r[3], "→", r[5], "|", r[8][:160], "| từ mốc" if r[9] else "")
    print("Ghi:", out)
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
