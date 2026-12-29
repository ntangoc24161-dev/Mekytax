"""Phân tích bảng lương tháng của công ty (sheet LCT, BCC) và đối chiếu sổ TK 334, quyết toán TNCN, danh sách đóng bảo hiểm.

    python phan_tich_bang_luong.py <cau_hinh_ho_so.json> [--thu-muc "2. HO SO NNT CUNG CAP/2.4*"]

Xuất Phan_tich_bang_luong_<MST>_<kỳ>.xlsx (NỘI BỘ) vào thư mục kết quả. Chỉ đọc hồ sơ. Năm không có nguồn thì để trống.
"""
import argparse
import collections
import datetime as dt
import hashlib
import re
import sys
import unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.dont_write_bytecode = True
D = Path(__file__).resolve().parent
sys.path[:0] = [str(D), str(D.parents[1] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts")]
from cau_con_sot import LD  # noqa: E402
from kq2_chung import DuLieu  # noqa: E402

# lương tối thiểu vùng I theo ngày hiệu lực (NĐ 90/2019, 38/2022, 74/2024)
TOI_THIEU = ((dt.date(2024, 7, 1), 4_960_000), (dt.date(2022, 7, 1), 4_680_000), (dt.date(2020, 1, 1), 4_420_000))


def ten_chuan(s):
    return " ".join(unicodedata.normalize("NFC", str(s or "")).casefold().split())


def n(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def doc_thang(p):
    """(năm, tháng, [người], {tên: ngày công trên bảng chấm công}, ngày công chuẩn, [lỗi đọc])."""
    m = re.search(r"T(\d{1,2})\.(20\d\d)", p.name)
    if not m:
        return None
    thang, nam = int(m[1]), int(m[2])
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    try:
        sh = {w.title.strip().upper(): w for w in wb.worksheets}
        rows = list(sh["LCT"].iter_rows(values_only=True))
        h = next(i for i, r in enumerate(rows[:20]) if r and str(r[0]).strip() == "MSNV")
        t = next(j for j, x in enumerate(rows[h]) if x and "tổng thu nhập" in ten_chuan(x))
        chuan = None
        for r in rows[:h]:
            for j, x in enumerate(r):
                if x and ten_chuan(x).startswith("ngày công chuẩn"):
                    chuan = next((v for v in r[j + 1:j + 4] if isinstance(v, (int, float))), None)
                    break
            if chuan:
                break
        ca = next((j for r in rows[h:h + 3] for j, x in enumerate(r) if ten_chuan(x) == "ăn giữa ca"), None)
        ds = []
        for r in rows[h + 1:]:
            if not (r and re.fullmatch(r"\d{3,5}", str(r[0] or "").strip()) and isinstance(r[1], str) and len(r[1].strip()) > 3
                    and not r[1].startswith("#")):
                continue
            ds.append(dict(ma=str(r[0]).strip(), ten=" ".join(r[1].split()), cv=str(r[2] or ""), muc=n(r[3]), cong=n(r[4]), luong=n(r[5]),
                           gio=sum(n(r[t - k]) for k in (9, 7, 5, 3)), ot=n(r[t - 1]), tong=n(r[t]), bh=n(r[t + 5]), npt=n(r[t + 7]),
                           mien=n(r[t + 8]), an_ca=n(r[ca]) if ca is not None else 0.0, thue=n(r[t + 10]), linh=n(r[t + 13])))
        cham = {}
        if "BCC" in sh:
            for r in sh["BCC"].iter_rows(values_only=True):
                if r and re.fullmatch(r"\d{3,5}", str(r[0] or "").strip()) and isinstance(r[1], str):
                    cham[ten_chuan(r[1])] = n(r[3])
    finally:
        wb.close()
    return nam, thang, ds, cham, chuan


def doc_bao_hiem(thu):
    """{năm: {tên: số tháng có đóng}} từ tệp theo dõi đóng bảo hiểm."""
    ra = {}
    for p in sorted(thu.rglob("*.xlsx")):
        if "BẢO HIỂM" not in unicodedata.normalize("NFC", p.name).upper():
            continue
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        for ws in wb.worksheets:
            if not ws.title.strip().isdigit():
                continue
            rows = list(ws.iter_rows(values_only=True))
            h = next((i for i, r in enumerate(rows[:12]) if any(x and "tháng 01" in ten_chuan(x) for x in r)), None)
            if h is None:
                continue
            c0 = next(j for j, x in enumerate(rows[h]) if x and "tháng 01" in ten_chuan(x))
            ra[int(ws.title)] = {ten_chuan(r[1]): sum(n(v) > 0 for v in r[c0:c0 + 12]) for r in rows[h + 1:]
                                 if r and isinstance(r[0], (int, float)) and isinstance(r[1], str)}
        wb.close()
        break
    return ra


def doc_mau_chung(p):
    """Bảng lương một dòng tiêu đề "Họ và tên" hoặc "Tên nhân viên" (mẫu phần mềm kế toán, mẫu lương khoán): mỗi sheet một tháng.

    Cột không có trên mẫu (ngày công, làm thêm, khoản miễn) để 0. Tháng lấy ở tiêu đề sheet, không có thì ở tên tệp."""
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    ra = []
    try:
        for ws in wb.worksheets:
            ws.reset_dimensions()
            rows = list(ws.iter_rows(values_only=True))
            h = next((i for i, r in enumerate(rows[:20]) if any(ten_chuan(x) in ("họ và tên", "tên nhân viên") for x in r)), None)
            if h is None:
                continue
            ky = None
            for chuoi in [ten_chuan(x) for r in rows[:h] for x in r if x] + [ten_chuan(p.stem)]:
                m = re.search(r"tháng (\d{1,2}) năm (20\d\d)", chuoi)
                if m:
                    ky = (int(m[2]), int(m[1]))
                    break
            if not ky:
                continue
            duoi = rows[h + 1] if h + 1 < len(rows) else ()

            def cot(*tu, hang=rows[h]):
                return next((j for j, x in enumerate(hang) if x and any(t in ten_chuan(x) for t in tu)), None)

            c_ten = cot("họ và tên", "tên nhân viên")
            c_tong = cot("tổng số", "tổng lương", "tổng thu nhập")
            if c_tong is None:
                continue
            c = dict(ma=cot("mã nhân viên"), cv=cot("chức danh", "chức vụ"), muc=cot("lương cơ bản", "lương khoán"), cong=cot("ngày công"),
                     linh=cot("còn được lĩnh", "thực lĩnh"), thue=cot("thuế tncn", hang=duoi))
            c_bh = []
            for t in ("bhxh", "bhyt", "bhtn"):
                j = cot(t, hang=duoi)  # cột đầu tiên là phần trừ người lao động
                if j is not None:
                    c_bh.append(j)

            def lay(r, j):
                return r[j] if j is not None and j < len(r) else None

            ds = []
            for r in rows[h + 1:]:
                ten, tong = lay(r, c_ten), n(lay(r, c_tong))
                if not (isinstance(ten, str) and len(ten.split()) >= 2 and tong > 0) or ten_chuan(ten).startswith(("tổng", "số dòng", "cộng")):
                    continue
                ds.append(dict(ma=str(lay(r, c["ma"]) or ""), ten=" ".join(ten.split()), cv=str(lay(r, c["cv"]) or ""), muc=n(lay(r, c["muc"])),
                               cong=n(lay(r, c["cong"])), luong=tong, gio=0.0, ot=0.0, tong=tong, bh=sum(n(lay(r, j)) for j in c_bh), npt=0.0,
                               mien=0.0, an_ca=0.0, thue=n(lay(r, c["thue"])), linh=n(lay(r, c["linh"]))))
            if ds:
                ra.append((ky[0], ky[1], ds, {}, None))
    finally:
        wb.close()
    return ra


def doc_het(thu):
    """({(năm, tháng): doc_thang(...)}, [lỗi]) cho mọi tệp bảng lương trong thư mục."""
    thang, loi, da_thay = {}, [], {}
    for p in sorted(thu.rglob("*.xlsx"), key=lambda p: (len(p.parts), p.name)):
        if p.name.startswith("~$") or not re.search(r"BANG LUONG.*T\d{1,2}\.20\d\d", p.name, re.I):
            continue
        bam = hashlib.md5(p.read_bytes()).hexdigest()
        try:
            k = doc_thang(p)
        except (KeyError, StopIteration, IndexError) as e:
            loi.append(f"{p.name}: không đọc được ({type(e).__name__})")
            continue
        khoa = (k[0], k[1])
        if khoa in thang:
            if da_thay[khoa] != bam:
                loi.append(f"Hai tệp khác nhau cho tháng {k[1]}/{k[0]}: chỉ dùng tệp ở thư mục ngoài; bản kia {p.relative_to(thu)}")
            continue
        thang[khoa], da_thay[khoa] = k, bam
    for p in sorted(thu.rglob("*.xlsx"), key=lambda p: (len(p.parts), p.name)):
        ten = unicodedata.normalize("NFC", p.name).lower()
        if p.name.startswith("~$") or not re.search(r"l(ương|uong)", ten) or re.search(r"BANG LUONG.*T\d{1,2}\.20\d\d", p.name, re.I):
            continue
        try:
            ks = doc_mau_chung(p)
        except Exception as e:  # tệp hỏng thì báo, không coi là không có lương
            loi.append(f"{p.name}: không đọc được ({type(e).__name__})")
            continue
        for k in ks:
            khoa, bam = (k[0], k[1]), sorted((x["ten"], round(x["tong"])) for x in k[2])
            if khoa in thang:
                if khoa in da_thay and da_thay[khoa] != bam:
                    loi.append(f"Hai tệp khác nhau cho tháng {k[1]}/{k[0]}: chỉ dùng tệp đọc trước; bản kia {p.relative_to(thu)}")
                continue
            thang[khoa], da_thay[khoa] = k, bam
    return thang, loi


def an_giua_ca(d, thu_muc="2. HO SO NNT CUNG CAP/2.4*"):
    """{năm: tổng tiền ăn giữa ca trên bảng lương}."""
    thu = next((p for p in sorted(d.h.goc.glob(thu_muc)) if p.is_dir()), None)
    ra = collections.Counter()
    for (y, _), (_, _, ds, _, _) in (doc_het(thu)[0] if thu else {}).items():
        ra[y] += sum(x["an_ca"] for x in ds)
    return dict(ra)


def cau_hoi(d, thu_muc="2. HO SO NNT CUNG CAP/2.4*"):
    """Câu hỏi gửi công ty từ bảng lương (viết trung tính, chỉ dùng hồ sơ của chính công ty). Cùng khuôn với cau_con_sot."""
    thu = next((p for p in sorted(d.h.goc.glob(thu_muc)) if p.is_dir()), None)
    thang, _ = doc_het(thu) if thu else ({}, [])
    if not thang:
        return []
    nam = sorted({y for y, _ in thang})
    co334, chi_tm = collections.Counter(), collections.Counter()
    for l in d.nkc:
        if l["tk"].startswith("334"):
            co334[(l["y"], l["gs"].month)] += l["co"]
            if l["du"].startswith("111"):
                chi_tm[l["y"]] += l["no"]
    nguoi, ten_goc = collections.defaultdict(lambda: [0, 0.0, 0.0]), {}
    gio_cong, bh, mien = [], collections.defaultdict(lambda: [set(), 0]), collections.defaultdict(lambda: [0.0, 0])
    lap, truoc = [], None
    for (y, m), (_, _, ds, _, chuan) in sorted(thang.items()):
        tran = 60 if y == 2022 and m >= 4 else 40
        for x in ds:
            k = ten_chuan(x["ten"])
            ten_goc.setdefault(k, x["ten"])
            g = nguoi[(y, k)]
            g[0] += 1
            g[1] += x["tong"]
            g[2] += x["mien"]
            bh[y][0].add(k)
            if x["mien"]:
                mien[y][0] += x["mien"]
                mien[y][1] += 1
            if x["gio"] > tran or (chuan and x["cong"] > chuan):
                gio_cong.append([f"T{m}/{y}", x["ten"], x["cong"], chuan, x["gio"], round(x["ot"])])
        bh[y][1] = max(bh[y][1], sum(x["bh"] > 0 for x in ds))
        dau = sorted((ten_chuan(x["ten"]), round(x["tong"])) for x in ds)
        if truoc and dau == truoc[0]:
            lap.append([f"Bảng lương T{m}/{y} giống bảng lương T{truoc[1][1]}/{truoc[1][0]} về từng người và số tiền", f"T{m}/{y}"])
        truoc = (dau, (y, m))

    ra = []

    def them(ten_sheet, noi_dung, so_tien, cach_hieu, chung_tu, cot, dong, rong):
        if dong:
            n_ = len(cot)
            ra.append(dict(ten_sheet=ten_sheet, nhom=LD, noi_dung=noi_dung, so_tien=so_tien, cach_hieu=cach_hieu, chung_tu=chung_tu,
                           cot=cot + ["Giải trình của công ty", "Chứng từ kèm theo"], dong=[r[:n_] + [None, None] for r in dong],
                           rong=(10,) + rong + (40, 26)))

    lech = []
    for y in nam:
        qt = collections.Counter()
        for x in d.nld(y):
            qt[ten_chuan(x["ten"])] += x["tnct"]
            ten_goc.setdefault(ten_chuan(x["ten"]), x["ten"])
        if not qt:
            continue
        for (yy, k), (so_thang, tong, m_) in sorted(nguoi.items()):
            if yy == y and abs(tong - m_ - qt.get(k, 0)) > 5_000_000:
                lech.append([str(y), ten_goc[k], so_thang, round(tong), round(m_), round(qt[k]) if k in qt else "Không thấy tên",
                             round(tong - m_ - qt.get(k, 0))])
        lech += [[str(y), ten_goc[k], 0, 0, 0, round(v), round(-v)] for k, v in sorted(qt.items()) if (y, k) not in nguoi and v > 5_000_000]
    them("P1_Luong_quyet_toan", "Giải trình chênh lệch theo từng người giữa bảng lương (sau khoản ghi miễn) và thu nhập chịu thuế trên quyết toán thuế TNCN; "
         "gồm người có tên ở một bên mà không có ở bên kia (đối chiếu theo họ tên).", sum(abs(r[6]) for r in lech), "Tổng chênh lệch theo từng người, không bù trừ",
         "Bảng lương có chữ ký, hợp đồng lao động, mã số thuế cá nhân, tờ khai bổ sung nếu sai",
         ["Năm", "Họ và tên", "Số tháng", "Tổng thu nhập", "Khoản ghi miễn", "Trên quyết toán", "Chênh lệch"], lech, (8, 30, 9, 16, 15, 17, 16))
    so = []
    for (y, m), (_, _, ds, _, _) in sorted(thang.items()):
        if y in d.nam_nkc:
            bl = sum(x["tong"] - x["bh"] for x in ds)
            if abs(co334[(y, m)] - bl) > 1_000_000:
                so.append([f"T{m}/{y}", round(co334[(y, m)]), round(bl), round(co334[(y, m)] - bl)])
    them("P2_Luong_so_ke_toan", "Giải trình chênh lệch từng tháng giữa phát sinh Có TK 334 và bảng lương sau khi trừ bảo hiểm; cung cấp bảng tính, "
         "quyết định chi của các khoản không có trên bảng lương tháng (nếu có lương tháng 13, thưởng).", sum(abs(r[3]) for r in so), "Tổng chênh lệch các tháng",
         "Sổ cái TK 334, bảng thanh toán lương, thưởng, quyết định, quy chế lương", ["Kỳ", "Phát sinh Có TK 334", "Bảng lương sau bảo hiểm", "Chênh lệch"], so,
         (10, 20, 22, 18))
    tm = [[str(y), round(v)] for y, v in sorted(chi_tm.items()) if v]
    them("P3_Chi_luong_tien_mat", "Cung cấp chứng từ chi trả lương bằng tiền mặt: phiếu chi và bảng lương có chữ ký người nhận từng tháng.",
         sum(r[1] for r in tm), "Chi lương bằng tiền mặt theo sổ kế toán", "Phiếu chi, bảng lương có chữ ký, sổ quỹ",
         ["Năm", "Chi lương bằng tiền mặt theo sổ"], tm, (10, 28))
    them("P4_Ngay_cong_lam_them", "Giải trình các trường hợp ngày công tính lương lớn hơn ngày công chuẩn hoặc làm thêm trên 40 giờ trong tháng "
         "(60 giờ từ tháng 4 đến tháng 12/2022): chấm công thực tế, thỏa thuận làm thêm.", sum(r[5] for r in gio_cong), "Tiền làm thêm giờ của các dòng liệt kê",
         "Bảng chấm công, bảng chấm công làm thêm, thỏa thuận làm thêm giờ, quy chế lương",
         ["Kỳ", "Họ và tên", "Ngày công tính lương", "Ngày công chuẩn", "Giờ làm thêm", "Tiền làm thêm"], gio_cong, (10, 30, 14, 14, 12, 16))
    mi = [[str(y), round(v), c, round(v / c)] for y, (v, c) in sorted(mien.items()) if c]
    them("P5_Khoan_mien_thue", "Giải trình cấu thành khoản thu nhập ghi miễn trên bảng lương (ăn giữa ca, điện thoại, khoản khác): mức hưởng, "
         "quy định tại quy chế hoặc hợp đồng lao động.", sum(r[1] for r in mi), "Tổng khoản ghi miễn trên bảng lương", "Quy chế lương, thưởng, hợp đồng lao động",
         ["Năm", "Tổng khoản ghi miễn", "Số lượt người-tháng", "Bình quân một lượt"], mi, (10, 22, 20, 20))
    bhx = [[str(y), len(v[0]), v[1]] for y, v in sorted(bh.items()) if v[1] < len(v[0])]
    them("P6_Bao_hiem_bang_luong", "Giải trình số người bị trừ bảo hiểm trên bảng lương ít hơn số người có tên trong năm.", None,
         "So số người, không phải số tiền", "Hợp đồng lao động, danh sách đóng bảo hiểm hằng tháng, cam kết hoặc lý do không tham gia",
         ["Năm", "Số người có tên trên bảng lương", "Số người bị trừ bảo hiểm cao nhất trong một tháng"], bhx, (10, 26, 30))
    thieu = [[f"Chưa cung cấp bảng lương năm {y}", str(y)] for y in d.ky if y not in nam]
    thieu += [[f"Chưa cung cấp bảng lương tháng {m}/{y}", f"T{m}/{y}"] for y in nam for m in range(1, 13) if (y, m) not in thang]
    them("P7_Bang_luong_bo_sung", "Cung cấp bảng lương, bảng chấm công còn thiếu và xác nhận các bảng lương trùng nội dung giữa hai tháng.", None,
         "Danh mục hồ sơ", "Bảng lương, bảng chấm công, chứng từ chi trả", ["Nội dung", "Kỳ"], thieu + lap, (70, 12))
    return ra


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--thu-muc", default="2. HO SO NNT CUNG CAP/2.4*")
    a = ap.parse_args(argv)
    d = DuLieu(a.cau_hinh)
    thu = next(p for p in sorted(d.h.goc.glob(a.thu_muc)) if p.is_dir())
    thang, loi = doc_het(thu)
    nam = sorted({y for y, _ in thang})
    bao_hiem = doc_bao_hiem(thu)

    co334, no334 = collections.Counter(), collections.defaultdict(collections.Counter)
    co_thang = collections.Counter()
    for l in d.nkc:
        if l["tk"].startswith("334"):
            co_thang[(l["y"], l["gs"].month)] += l["co"]
            co334[l["y"]] += l["co"]
            if l["no"]:
                du = l["du"][:3]
                no334[l["y"]]["111" if du == "111" else "112" if du == "112" else "khác"] += l["no"]
    qt = {y: collections.Counter() for y in d.ky}
    ten_goc = {}
    for y in d.ky:
        for x in d.nld(y):
            qt[y][ten_chuan(x["ten"])] += x["tnct"]
            ten_goc[ten_chuan(x["ten"])] = x["ten"]

    nguoi = collections.defaultdict(lambda: dict(thang=0, tong=0.0, bh=0.0, thue=0.0, mien=0.0, ot=0.0, gio=0.0, linh=0.0, cv=set()))
    theo_thang, dau_hieu = [], []
    truoc = None
    for (y, m), (_, _, ds, cham, chuan) in sorted(thang.items()):
        ngay = dt.date(y, m, 1)
        tt = next(v for tu, v in TOI_THIEU if ngay >= tu)
        trung = [t for t, c in collections.Counter(ten_chuan(x["ten"]) for x in ds).items() if c > 1]
        if trung:
            dau_hieu.append(("Một người xuất hiện hai lần trong tháng", y, m, "; ".join(trung), None))
        for x in ds:
            k = ten_chuan(x["ten"])
            ten_goc.setdefault(k, x["ten"])
            g = nguoi[(y, k)]
            g["thang"] += 1
            g["cv"].add(x["cv"])
            for f in ("tong", "bh", "thue", "mien", "ot", "gio", "linh"):
                g[f] += x[f]
            if chuan and x["cong"] > chuan:
                dau_hieu.append(("Ngày công tính lương lớn hơn ngày công chuẩn", y, m, f"{x['ten']}: {x['cong']:g}/{chuan:g}", None))
            if k in cham and abs(cham[k] - x["cong"]) > 0.5:
                dau_hieu.append(("Ngày công trên bảng lương khác bảng chấm công", y, m, f"{x['ten']}: lương {x['cong']:g}, chấm công {cham[k]:g}", x["luong"]))
            tran = 60 if y == 2022 and m >= 4 else 40
            if x["gio"] > tran:
                dau_hieu.append((f"Giờ làm thêm trên {tran} giờ trong tháng", y, m, f"{x['ten']}: {x['gio']:g} giờ", x["ot"]))
            if 0 < x["muc"] < tt:
                dau_hieu.append(("Mức lương cơ bản thấp hơn lương tối thiểu vùng I", y, m, f"{x['ten']}: {x['muc']:,.0f} < {tt:,.0f}", None))
        dong = (y, m, len(ds), sum(x["tong"] for x in ds), sum(x["ot"] for x in ds), sum(x["gio"] for x in ds), sum(x["bh"] for x in ds),
                sum(x["bh"] > 0 for x in ds), sum(x["thue"] for x in ds), sum(x["linh"] for x in ds), len(cham))
        theo_thang.append(dong)
        dau = sorted((ten_chuan(x["ten"]), round(x["tong"])) for x in ds)
        if truoc and dau == truoc[0]:
            dau_hieu.append(("Bảng lương giống hệt tháng liền trước (từng người, từng số tiền)", y, m, f"giống T{truoc[1][1]}/{truoc[1][0]}", dong[3]))
        truoc = (dau, (y, m))
    for y in nam:
        thieu = [m for m in range(1, 13) if (y, m) not in thang]
        if thieu:
            dau_hieu.append(("Thiếu bảng lương tháng", y, None, ", ".join(f"T{m}" for m in thieu), None))
    for y in d.ky:
        if y not in nam and not qt[y]:  # năm đã có quyết toán TNCN thì không coi là thiếu
            dau_hieu.append(("Không có bảng lương cả năm", y, None, "Công ty chưa cung cấp", None))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def sheet(ten, tieu_de, ghi_chu, cot, dong, rong, tien=()):
        ws = wb.create_sheet(ten)
        ws.append([tieu_de])
        ws.append([ghi_chu])
        ws.append([])
        ws.append(cot)
        for r in dong:
            ws.append(list(r))
        v = Side(style="thin", color="A6A6A6")
        for row in ws.iter_rows():
            for c in row:
                c.font = Font(name="Times New Roman", size=13 if c.row == 1 else 10, bold=c.row in (1, 4), color="FFFFFF" if c.row == 4 else "000000")
                if c.row >= 4:
                    c.border = Border(left=v, right=v, top=v, bottom=v)
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                    if c.row == 4:
                        c.fill = PatternFill("solid", fgColor="1F4E78")
                    elif c.column - 1 in tien:
                        c.number_format = "#,##0;-#,##0"
        for i, w in enumerate(rong):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
        ws.freeze_panes = "C5"
        ws.auto_filter.ref = f"A4:{openpyxl.utils.get_column_letter(len(cot))}{max(4, ws.max_row)}"
        ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    ten_cty = f"{d.h.ten} - MST {d.h.mst}"
    tong_nam = []
    for y in d.ky:
        ds = [r for r in theo_thang if r[0] == y]
        q = qt[y]
        bl = {k for (yy, k) in nguoi if yy == y}
        co = bool(ds)
        tn = sum(r[3] for r in ds) if co else None
        mien = sum(g["mien"] for (yy, _), g in nguoi.items() if yy == y) if co else None
        so_co = round(co334[y]) if y in d.nam_nkc else None
        tqt = round(sum(q.values())) if q else None
        tong_nam.append((y, len(ds) if co else None, len(bl) if co else None, round(tn) if co else None, round(sum(r[4] for r in ds)) if co else None,
                         round(sum(r[6] for r in ds)) if co else None, round(sum(r[8] for r in ds)) if co else None,
                         so_co, round(tn - so_co) if co and so_co is not None else None,
                         round(no334[y]["111"]) if y in d.nam_nkc else None, round(no334[y]["112"]) if y in d.nam_nkc else None,
                         len(q) or None, tqt, round(tn - mien - tqt) if co and tqt is not None else None,
                         len(bao_hiem[y]) if y in bao_hiem else None,
                         round(so_co - tqt) if so_co is not None and tqt is not None else None))
    tien = (3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 15)
    sheet("Tong_hop_nam", f"TỔNG HỢP BẢNG LƯƠNG THEO NĂM - {ten_cty}",
          "Lương lấy theo tờ khai quyết toán TNCN hằng năm. Năm không có bảng lương tháng thì không so tháng. Chênh (7) = bảng lương trừ phát sinh Có TK 334. Chênh QT = tổng thu nhập trừ khoản ghi miễn trên bảng lương trừ thu nhập chịu thuế quyết toán TNCN. Cột cuối = phát sinh Có TK 334 trừ thu nhập chịu thuế quyết toán TNCN (chỉ là điểm đối chiếu, không phải kết luận).",
          ["Năm", "Số tháng có bảng lương", "Số người trên bảng lương", "Tổng thu nhập", "Trong đó làm thêm giờ", "Bảo hiểm trừ NLĐ", "Thuế TNCN trừ",
           "Phát sinh Có TK 334", "Chênh bảng lương - sổ", "Chi qua tiền mặt (Nợ 334/111)", "Chi qua ngân hàng (Nợ 334/112)", "Số người trên quyết toán TNCN",
           "Thu nhập chịu thuế trên quyết toán", "Chênh bảng lương (trừ miễn) - quyết toán", "Số người có tên trong danh sách đóng BH",
           "Chênh sổ TK 334 - thu nhập chịu thuế quyết toán"],
          tong_nam, (6, 11, 11, 16, 14, 14, 12, 16, 15, 16, 16, 12, 17, 18, 13, 18), tien)
    theo_thang = [r + ((round(co_thang[r[:2]]), round(co_thang[r[:2]] - (r[3] - r[6]))) if r[0] in d.nam_nkc else (None, None)) for r in theo_thang]
    sheet("Theo_thang", f"BẢNG LƯƠNG THEO THÁNG - {ten_cty}", "Nguồn: sheet LCT từng tệp. Chênh = phát sinh Có TK 334 trừ (tổng thu nhập - bảo hiểm trừ).",
          ["Năm", "Tháng", "Số người", "Tổng thu nhập", "Làm thêm giờ", "Số giờ làm thêm", "Bảo hiểm trừ", "Người bị trừ BH", "Thuế TNCN", "Thực lĩnh",
           "Số người trên bảng chấm công", "Phát sinh Có TK 334", "Chênh sổ - bảng lương sau BH"], theo_thang, (6, 7, 9, 16, 15, 12, 14, 12, 12, 16, 14, 16, 16), (3, 4, 5, 6, 8, 9, 11, 12))
    dong = []
    for (y, k), g in sorted(nguoi.items()):
        q = qt[y].get(k)
        bh = bao_hiem.get(y, {}).get(k)
        dong.append((y, ten_goc[k], ", ".join(sorted(g["cv"])), g["thang"], round(g["tong"]), round(g["mien"]), round(g["bh"]), round(g["thue"]),
                     round(g["gio"]), round(q) if q is not None else None, round(g["tong"] - g["mien"] - q) if q is not None else None,
                     bh, "Không có trên quyết toán" if q is None and qt[y] else ""))
    for y in d.ky:  # lương lấy theo quyết toán TNCN hằng năm: người có trên quyết toán nhưng không có trên bảng lương tháng vẫn liệt kê
        for k, v in qt[y].items():
            if (y, k) not in nguoi:
                dong.append((y, ten_goc[k], "", 0, 0, 0, 0, 0, 0, round(v), round(-v), bao_hiem.get(y, {}).get(k), "Có trên quyết toán, không có trên bảng lương"))
    dong.sort(key=lambda r: (r[0], r[1]))
    sheet("Theo_nguoi_nam", f"TỪNG NGƯỜI THEO NĂM - {ten_cty}", "So tên (không so mã số thuế vì bảng lương không ghi).",
          ["Năm", "Họ và tên", "Chức vụ", "Số tháng", "Tổng thu nhập", "Khoản ghi miễn", "Bảo hiểm trừ", "Thuế TNCN trừ", "Giờ làm thêm",
           "Thu nhập chịu thuế trên QT", "Chênh (BL - miễn - QT)", "Số tháng đóng BH theo danh sách", "Ghi chú"], dong,
          (6, 28, 18, 8, 15, 14, 12, 12, 10, 16, 15, 12, 40), (4, 5, 6, 7, 9, 10))
    sheet("Dau_hieu", f"ĐIỂM CẦN XEM TRÊN BẢNG LƯƠNG - {ten_cty}", "Chỉ là điểm cần xác minh, chưa phải kết luận.",
          ["Loại", "Năm", "Tháng", "Chi tiết", "Số tiền liên quan"], dau_hieu, (58, 6, 7, 60, 16), (4,))
    tom = collections.defaultdict(lambda: [0, 0.0])
    for loai, y, m, _, v in dau_hieu:
        tom[(loai, y)][0] += 1
        tom[(loai, y)][1] += v or 0
    sheet("Tom_tat_dau_hieu", f"TÓM TẮT ĐIỂM CẦN XEM - {ten_cty}", "; ".join(loi) or "Đọc được mọi tệp.",
          ["Loại", "Năm", "Số dòng", "Số tiền liên quan"], [(k[0], k[1], c, round(v) or None) for k, (c, v) in sorted(tom.items())], (62, 6, 10, 18), (3,))
    wb.move_sheet("Tom_tat_dau_hieu", -(len(wb.sheetnames) - 2))
    p = d.h.kq / f"Phan_tich_bang_luong_{d.h.mst}_{d.ky[0]}-{d.ky[-1]}.xlsx"
    wb.save(p)
    print(p.name, "| tháng đọc được", len(thang), "| lỗi", loi)
    for r in tong_nam:
        print(r)
    for k, (c, v) in sorted(tom.items()):
        print(" ", k[1], k[0], c, round(v))
    print("khớp tên với QT:", {y: f"{sum((y, k) in nguoi for k in qt[y])}/{len(qt[y])}" for y in nam})


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
