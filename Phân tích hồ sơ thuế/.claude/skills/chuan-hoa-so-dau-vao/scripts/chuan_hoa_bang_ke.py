"""Chuẩn hóa bảng kê mua vào, bán ra do công ty cung cấp về một tệp hai sheet Bang_ke_mua_vao, Bang_ke_ban_ra.

    python chuan_hoa_bang_ke.py <cau_hinh_ho_so.json> [--ver v1] [--ghi]

Nguồn: mẫu glob trong nguon.bang_ke_cty (chuỗi hoặc danh sách, tương đối với thu_muc_ho_so).
Nhận các bố cục đã gặp: bảng kê mỗi tháng một sheet (tiêu đề cột đổi giữa các tháng), danh sách hóa đơn
kết xuất từ cổng HĐĐT (sheet VAT RA, VAT VAO), tệp tờ khai HTKK (.xls, sheet PL 01-1 bán ra, PL 01-2 mua vào).
Cột nhận theo TÊN tiêu đề (bỏ dấu), không theo vị trí. Bỏ dòng Tổng, dòng hủy; trùng khớp hoàn toàn thì giữ một.
Kết quả: <thu_muc_ho_so>/4. KET QUA PHAN TICH/cau-thanh/Bang_ke_cty_chuan_hoa_<MST>_<ver>.xlsx
(cột So_HD, Ngay_HD, MST_goc, GT_chua_thue, Thue_GTGT, Ten_doitac, Mat_hang để thu_vien.doc_bang_ke đọc được).
Mặc định chỉ in tóm tắt; --ghi mới ghi tệp. Không ghi đè.
"""
import argparse
import collections
import json
import re
import sys
import unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

sys.dont_write_bytecode = True
SKILLS = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(SKILLS / "kiem-tra-cong-ho-so" / "scripts"))
import thu_vien as tv  # noqa: E402

MUA, BAN = "mua", "ban"
COT = ["So_HD", "Ngay_HD", "MST_goc", "GT_chua_thue", "Thue_GTGT", "Ten_doitac", "Mat_hang", "Ky_hieu", "Trang_thai", "Tep", "Sheet", "Dong"]


def bo_dau(s):
    s = unicodedata.normalize("NFD", str("" if s is None else s)).replace("đ", "d").replace("Đ", "D")
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().lower()


def chieu_sheet(ten_sheet, ten_tep):
    """mua / ban / None theo tên sheet, rồi tên tệp."""
    for s in (bo_dau(ten_sheet), bo_dau(ten_tep)):
        if re.search(r"01-1|01_1", s) and "td" not in s:
            return BAN
        if re.search(r"01-2|01_2", s) and "td" not in s:
            return MUA
        if re.search(r"\bra\b|ban ra", s):
            return BAN
        if re.search(r"\bvao\b|mua vao|\bmua\b", s):
            return MUA
    return None


# (khóa, các cụm tìm trong tiêu đề đã bỏ dấu, các cụm loại trừ)
MAU_COT = [
    ("so", ("so hoa don", "so hd"), ()),
    ("ngay", ("ngay hoa don", "ngay lap", "ngay, thang, nam lap", "ngay hd", "ngay chung tu"), ()),
    ("mst", ("ma so thue", "mst"), ()),
    ("ten", ("ten nguoi ban", "ten nguoi mua", "ten khach hang", "khach hang", "ten nha cung cap", "ten doi tac"), ()),
    ("gt", ("chua co thue", "chua thue", "tong tien hang", "doanh so", "doanh thu", "thanh tien", "gia tri hhdv"), ("thanh toan",)),
    ("thue", ("thue gtgt", "tong tien thue", "tien thue"), ("chua", "tk thue", "thue suat")),
    ("kh", ("ky hieu hoa don", "ky hieu"), ("mau so",)),
    ("hang", ("mat hang", "dien giai", "ten hang"), ()),
    ("tt", ("trang thai hoa don", "trang thai", "tk thue", "ghi chu"), ()),
]


def la_dong_nhom(r):
    """Dòng nhóm HHDV / dòng cộng: không gộp vào tiêu đề (chữ 'thuế GTGT' trong nhãn nhóm làm lệch cột)."""
    s = bo_dau(r[0] if r else "")
    return s.startswith("nhom ") or "nhom hhdv" in s or la_dong_tong(r)


def tim_tieu_de(rows):
    """(dòng tiêu đề, {khóa: cột}) hoặc None. Gộp hai dòng tiêu đề (mẫu HTKK có tiêu đề con ở dòng dưới)."""
    for h, r in enumerate(rows[:25]):
        if not any(k in bo_dau(c) for c in r for k in ("so hoa don", "so hd")):
            continue
        H = [bo_dau(c) for c in r]
        for k in (h - 1, h + 1):  # mẫu HTKK: tên cột ở dòng trên, tiêu đề con ở dòng dưới
            if 0 <= k < len(rows) and not la_dong_nhom(rows[k]):
                ke = [bo_dau(c) for c in rows[k]]
                H += [""] * (len(ke) - len(H))
                H = [(((ke[j] if j < len(ke) else "") + " " + a) if k < h else (a + " " + (ke[j] if j < len(ke) else ""))).strip()
                     for j, a in enumerate(H)]
        c = {}
        for k, tim, tru in MAU_COT:
            for t in tim:  # cụm trước ưu tiên hơn cụm sau; trùng thì lấy ô ngắn nhất (tránh nhãn nhóm)
                cung = [(j, x) for j, x in enumerate(H) if t in x and not any(z in x for z in tru) and j not in c.values()]
                if cung:
                    c[k] = min(cung, key=lambda p: (len(p[1]), p[0]))[0]
                    break
        if {"so", "ngay", "gt"} <= set(c):
            return h, c
    return None


def la_dong_tong(r):
    """Nhãn dòng cộng (Tổng, Tổng cộng, Cộng...). Không nhầm tên đối tác 'Công ty', 'Tổng công ty'."""
    for x in r:
        s = bo_dau(x) if isinstance(x, str) else ""
        if s and "cong ty" not in s and re.match(r"^(tong|cong)\b(\s*(cong|so|gia tri|doanh|tien|phat sinh)\b)?\s*:?\s*$|^tong (cong|so|gia tri|doanh)", s):
            return True
    return False


def la_huy(tt):
    s = bo_dau(tt)
    return any(k in s for k in ("huy", "bi thay the", "da xoa"))


def doc_tep(p, ky):
    """Trả (dòng, nhật ký từng sheet)."""
    ra, nk = [], []
    for ten, rows in tv.cac_sheet(p):
        ch = chieu_sheet(ten, p.name)
        tt = tim_tieu_de(rows)
        if ch is None or tt is None:
            nk.append((p.name, ten, "bỏ qua", "không nhận ra chiều mua/bán" if tt else "không có dòng tiêu đề Số hóa đơn", 0, 0, 0, 0))
            continue
        h, c = tt
        n = huy = 0
        gt = 0.0
        for i, r in enumerate(rows[h + 1:], start=h + 2):
            if not any(x not in (None, "") for x in r) or la_dong_tong(r):
                continue
            g = lambda k: r[c[k]] if k in c and c[k] < len(r) else ""  # noqa: E731
            d = tv.ngay(g("ngay"))
            so = tv.so_hd(g("so"))
            if not d or not so or d.year not in ky:
                continue
            trang = tv.chu(g("tt"))
            if la_huy(trang):
                huy += 1
                continue
            dong = dict(chieu=ch, So_HD=so, Ngay_HD=d, MST_goc=tv.mst(g("mst")), GT_chua_thue=tv.so_tien(g("gt")),
                        Thue_GTGT=tv.so_tien(g("thue")), Ten_doitac=tv.chu(g("ten")), Mat_hang=tv.chu(g("hang")),
                        Ky_hieu=tv.chu(g("kh")), Trang_thai=trang, Tep=p.name, Sheet=ten, Dong=i)
            ra.append(dong)
            n += 1
            gt += dong["GT_chua_thue"]
        nk.append((p.name, ten, "bán ra" if ch == BAN else "mua vào", ", ".join(f"{k}=cột {v + 1}" for k, v in c.items()), n, huy, gt, h + 1))
    return ra, nk


def bo_trung(dong):
    """Giữ một dòng khi trùng hoàn toàn chiều, ký hiệu, số, MST, ngày, tiền (tệp gộp lại nhiều lần)."""
    thay, ra, trung = set(), [], 0
    for x in dong:
        k = (x["chieu"], x["Ky_hieu"], x["So_HD"], x["MST_goc"], x["Ngay_HD"], round(x["GT_chua_thue"]), round(x["Thue_GTGT"]))
        if k in thay:
            trung += 1
            continue
        thay.add(k)
        ra.append(x)
    return ra, trung


def ghi(p, dong, nk, trung):
    wb = openpyxl.Workbook()
    dam, nen = Font(name="Times New Roman", bold=True), PatternFill("solid", fgColor="DDEBF7")
    for ten, ch in (("Bang_ke_mua_vao", MUA), ("Bang_ke_ban_ra", BAN)):
        ws = wb.active if ch == MUA else wb.create_sheet()
        ws.title = ten
        ws.append(COT)
        for c in ws[1]:
            c.font, c.fill = dam, nen
        for x in sorted((x for x in dong if x["chieu"] == ch), key=lambda x: (x["Ngay_HD"], x["So_HD"])):
            ws.append([x[k] for k in COT])
            ws.cell(ws.max_row, 2).number_format = "dd/mm/yyyy"
            for j in (4, 5):
                ws.cell(ws.max_row, j).number_format = "#,##0"
        ws.freeze_panes = "A2"
    ws = wb.create_sheet("Tong_thang")
    ws.append(["Chiều", "Năm", "Tháng", "Số dòng", "Giá trị chưa thuế", "Thuế GTGT"])
    tong = collections.defaultdict(lambda: [0, 0.0, 0.0])
    for x in dong:
        t = tong[(x["chieu"], x["Ngay_HD"].year, x["Ngay_HD"].month)]
        t[0] += 1
        t[1] += x["GT_chua_thue"]
        t[2] += x["Thue_GTGT"]
    for (ch, y, m), (n, g, t) in sorted(tong.items()):
        ws.append(["Bán ra" if ch == BAN else "Mua vào", y, m, n, g, t])
    ws = wb.create_sheet("Nhat_ky_doc")
    ws.append(["Tệp", "Sheet", "Chiều", "Cột nhận", "Số dòng lấy", "Dòng hủy bỏ qua", "Tổng chưa thuế", "Dòng tiêu đề"])
    for r in nk:
        ws.append(list(r))
    ws.append([f"Dòng trùng hoàn toàn đã bỏ: {trung}"])
    for w in wb.worksheets:
        for row in w.iter_rows():
            for c in row:
                if c.font is None or not c.font.bold:
                    c.font = Font(name="Times New Roman")
    wb.save(p)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("cau_hinh")
    ap.add_argument("--ver", default="v1")
    ap.add_argument("--ghi", action="store_true")
    a = ap.parse_args()
    cfg = json.loads(Path(a.cau_hinh).read_text(encoding="utf-8-sig"))
    goc, ky = Path(cfg["thu_muc_ho_so"]), {int(y) for y in cfg["ky"]}
    mau = cfg["nguon"].get("bang_ke_cty")
    if not mau:
        sys.exit("Chưa khai nguon.bang_ke_cty trong tệp cấu hình")
    tep = []
    for m in [mau] if isinstance(mau, str) else mau:
        tep += [p for p in tv.tim(goc, m, True) if p.suffix.lower() in (".xls", ".xlsx") and p not in tep]
    if not tep:
        sys.exit("Không thấy tệp bảng kê nào theo nguon.bang_ke_cty")
    dong, nk = [], []
    for p in tep:
        d, n = doc_tep(p, ky)
        dong += d
        nk += n
    dong, trung = bo_trung(dong)
    for r in nk:
        print(" | ".join(str(x) for x in r[:7]))
    t = collections.Counter((x["chieu"], x["Ngay_HD"].year) for x in dong)
    for (ch, y), n in sorted(t.items()):
        g = sum(x["GT_chua_thue"] for x in dong if x["chieu"] == ch and x["Ngay_HD"].year == y)
        print(f"{'Bán ra' if ch == BAN else 'Mua vào'} {y}: {n} dòng, chưa thuế {g:,.0f}")
    print(f"Trùng bỏ: {trung}")
    out = goc / "4. KET QUA PHAN TICH" / "cau-thanh" / f"Bang_ke_cty_chuan_hoa_{cfg['mst']}_{a.ver}.xlsx"
    if not a.ghi:
        print("Xem trước, chưa ghi. Thêm --ghi để ghi", out)
        return
    if out.exists():
        sys.exit(f"Đã có {out.name}: tăng --ver")
    out.parent.mkdir(parents=True, exist_ok=True)
    ghi(out, dong, nk, trung)
    print("Đã ghi", out)


if __name__ == "__main__":
    main()
