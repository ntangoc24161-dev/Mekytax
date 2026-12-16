"""Lập file mẫu 02 (HĐĐT + bảng kê + NLĐ) từ cau_hinh_ho_so.json. Sao phôi rồi điền. Không ghi đè.

    python lap_mau_02.py <cau_hinh_ho_so.json>
"""
import datetime as dt
import re
import shutil
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

sys.dont_write_bytecode = True
BRAIN = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(BRAIN / "skills" / "phan-tich-ho-so-thue" / "scripts" / "bo_dung"))
sys.path.insert(0, str(BRAIN / "skills" / "giai-doan-1-kiem-ke-danh-gia" / "scripts"))
import lap_kq1 as K1  # noqa: E402
import nguon as N  # noqa: E402

tv = N.tv
TNR = Font(name="Times New Roman", size=10)
TNR_B = Font(name="Times New Roman", size=10, bold=True)
TNR_B11 = Font(name="Times New Roman", size=11, bold=True)
MAU = [
    BRAIN / "thu-muc-mau-ho-so-doanh-nghiep" / "MAU_FILE_TONG_HOP" / "02_Tong_hop_dau_vao_HDDT_BangKe_NLD_MAU.xlsx",
    BRAIN / "thu-muc-mau-ho-so-doanh-nghiep" / "MAU_FILE_TONG_HOP" / "cu-v1.2" / "02_Tong_hop_dau_vao_HDDT_BangKe_NLD_MAU.xlsx",
]
TT_HD = {"1": "Hóa đơn mới", "2": "Hóa đơn thay thế", "3": "Hóa đơn điều chỉnh",
         "4": "Đã bị thay thế", "5": "Hóa đơn bị điều chỉnh", "6": "Đã hủy"}


def bt6(v):
    d = tv.mst(v)
    if len(d) in (9, 12):
        d = "0" + d
    return f"{d[:10]}-{d[10:]}" if len(d) == 13 else d


def so_or_none(v):
    if v in (None, ""):
        return None
    return tv.so_tien(v)


_DAU_VI = re.compile(
    r"[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
    r"ÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴĐ]"
)


def chu_ten(v):
    """Tên đã Unicode thì giữ nguyên: không chạy VNI (HOÀI bị đổi thành HỒI)."""
    s = str("" if v is None else v).strip()
    if _DAU_VI.search(s):
        return s
    return tv.chu(v)


def tim_mau():
    for p in MAU:
        if p.is_file():
            return p
    raise SystemExit("Không thấy phôi 02_Tong_hop_dau_vao_HDDT_BangKe_NLD_MAU.xlsx")


def g_cot(cot, r, *ten):
    for t in ten:
        for k, j in cot.items():
            if k.startswith(t):
                return r[j] if j < len(r) else ""
    return ""


def doc_hddt_day_du(p, ky, ban_ra=False):
    sheets = tv.cac_sheet(p)
    can = ("bán ra", "ban ra") if ban_ra else ("mua vào", "mua vao")
    rows = next((r for t, r in sheets if len(sheets) > 1 and tv.chuan(t) in can), sheets[0][1])
    i = tv.dong_tieu_de(rows, "Số hóa đơn")
    cot = {}
    for j, v in enumerate(rows[i]):
        cot.setdefault(str(v).strip(), j)
    ra = []
    for r in rows[i + 1:]:
        ngay = tv.ngay(g_cot(cot, r, "Ngày lập"))
        if not ngay or ngay.year not in ky:
            continue
        tt = tv.chu(g_cot(cot, r, "Tình trạng", "Trạng thái"))
        loai = tv.hoa_don_bi_loai(tt)
        ts = g_cot(cot, r, "Thuế suất")
        ra.append(dict(
            ky=f"{ngay.year}-Q{(ngay.month - 1) // 3 + 1}",
            kh=tv.chu(g_cot(cot, r, "Ký hiệu HĐ")),
            so=tv.chu(g_cot(cot, r, "Số hóa đơn")),
            ngay=ngay,
            mst_nb=bt6(g_cot(cot, r, "MST người bán")),
            ten_nb=chu_ten(g_cot(cot, r, "Tên người bán")),
            mst_nm=bt6(g_cot(cot, r, "MST người mua")),
            ten_nm=chu_ten(g_cot(cot, r, "Tên người mua")),
            hang=chu_ten(g_cot(cot, r, "Mặt hàng")),
            dvt=tv.chu(g_cot(cot, r, "Đơn vị tính")) or None,
            sl=so_or_none(g_cot(cot, r, "Số lượng")),
            dg=so_or_none(g_cot(cot, r, "Đơn giá")),
            gt=so_or_none(g_cot(cot, r, "Tiền chưa thuế", "Tổng tiền chưa thuế")),
            ts=so_or_none(ts) if str(ts).strip().rstrip("%") else None,
            thue=so_or_none(g_cot(cot, r, "Tiền thuế", "Tổng tiền thuế")),
            tong=so_or_none(g_cot(cot, r, "Tổng thanh toán", "Tổng tiền thanh toán")),
            tt=TT_HD.get(str(tt).strip(), tt or ""),
            huy="Có" if loai else "Không",
            tep=p.name,
        ))
    return ra


def doc_bk_chuan(p, ky, ban_ra=False):
    sheets = tv.cac_sheet(p)
    ten = "bang_ke_ban_ra" if ban_ra else "bang_ke_mua_vao"
    rows = next((r for t, r in sheets if tv.chuan(t) == ten), None)
    if not rows:
        return []
    h = next(i for i, r in enumerate(rows[:10]) if any(tv.chuan(c) == "so_hd" for c in r))
    H = [tv.chuan(x) for x in rows[h]]
    ix = {k: H.index(k) if k in H else None for k in ("so_hd", "ngay_hd", "mst_goc", "gt_chua_thue",
                                                       "thue_gtgt", "ten_doitac", "mat_hang", "ky_hieu", "tep")}
    ra = []
    for r in rows[h + 1:]:
        d = tv.ngay(r[ix["ngay_hd"]])
        if not d or d.year not in ky:
            continue
        gt = tv.so_tien(r[ix["gt_chua_thue"]])
        thue = tv.so_tien(r[ix["thue_gtgt"]])
        ra.append(dict(
            ky=f"{d.year}-Q{(d.month - 1) // 3 + 1}",
            kh=tv.chu(r[ix["ky_hieu"]]) if ix["ky_hieu"] is not None else "",
            so=tv.chu(r[ix["so_hd"]]),
            ngay=d,
            mst=bt6(r[ix["mst_goc"]]),
            ten=chu_ten(r[ix["ten_doitac"]]),
            hang=chu_ten(r[ix["mat_hang"]]) if ix["mat_hang"] is not None else "",
            gt=gt, thue=thue, tong=gt + thue,
            ts=round(thue / gt * 100, 4) if gt else None,
            tep=tv.chu(r[ix["tep"]]) if ix["tep"] is not None else p.name,
        ))
    return ra


def xoa_mau_dong(ws, dau=6):
    if ws.max_row and ws.max_row >= dau:
        ws.delete_rows(dau, ws.max_row - dau + 1)


def to_tnr(c, bold=False, size=10):
    c.font = Font(name="Times New Roman", size=size, bold=bold)


def dien_dong(ws, r, vals, tien=(), ngay=()):
    for i, v in enumerate(vals, 1):
        o = ws.cell(r, i, v)
        to_tnr(o)
        o.alignment = Alignment(vertical="center", wrap_text=i in (7, 8, 10))
        if i in ngay and isinstance(v, (dt.date, dt.datetime)):
            o.number_format = "dd/mm/yyyy"
        elif i in tien and isinstance(v, (int, float)):
            o.number_format = "#,##0"


def dong_tong(ws, r, n, n_ok, cot_tien, cot_huy=None, dau=6):
    cuoi = r - 1
    o = ws.cell(r, 2, f"TỔNG CỘNG ({n} dòng; hợp lệ {n_ok})" if cot_huy else f"TỔNG CỘNG ({n} dòng dữ liệu)")
    to_tnr(o, bold=True)
    if cuoi < dau:
        return
    for c in cot_tien:
        col = L(c)
        if cot_huy:
            o = ws.cell(r, c, f'=SUMIFS({col}{dau}:{col}{cuoi},{L(cot_huy)}{dau}:{L(cot_huy)}{cuoi},"Không")')
        else:
            o = ws.cell(r, c, f"=SUM({col}{dau}:{col}{cuoi})")
        to_tnr(o, bold=True)
        o.number_format = "#,##0"


def fit(ws, rong):
    for i, w in enumerate(rong, 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = "A6"
    last = max(ws.max_row or 5, 5)
    ws.auto_filter.ref = f"A5:{L(ws.max_column)}{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 8
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_view.showGridLines = True


def tieu_dn(h):
    return f"Doanh nghiệp: {h.ten} - MST: {h.mst} - Kỳ: {h.ky[0]} → {h.ky[-1]}"


def dien_hddt(ws, h, dong, mua):
    xoa_mau_dong(ws)
    ws["A2"] = tieu_dn(h)
    to_tnr(ws["A2"], bold=True, size=11)
    n_ok = 0
    for i, x in enumerate(dong, 1):
        n_ok += x["huy"] != "Có"
        dien_dong(ws, 5 + i, (
            i, x["ky"], x["kh"], x["so"], x["ngay"], x["mst_nb"], x["ten_nb"], x["mst_nm"], x["ten_nm"],
            x["hang"], x["dvt"], x["sl"], x["dg"], x["gt"], x["ts"], x["thue"], x["tong"],
            x["tt"], x["huy"], None, x["tep"],
        ), tien=(12, 13, 14, 16, 17), ngay=(5,))
    dong_tong(ws, 6 + len(dong), len(dong), n_ok, (14, 16, 17), cot_huy=19)
    fit(ws, (6, 12, 12, 12, 12, 16, 42, 16, 42, 28, 10, 12, 12, 16, 12, 14, 16, 16, 16, 14, 36))
    return n_ok


def dien_bk(ws, h, dong):
    xoa_mau_dong(ws)
    ws["A2"] = tieu_dn(h)
    to_tnr(ws["A2"], bold=True, size=11)
    for i, x in enumerate(dong, 1):
        dien_dong(ws, 5 + i, (
            i, x["ky"], x["kh"], x["so"], x["ngay"], x["mst"], x["ten"], x["hang"], None, None,
            x["gt"], x["ts"], x["thue"], x["tong"], None, "Có", x["tep"],
        ), tien=(11, 13, 14), ngay=(5,))
    dong_tong(ws, 6 + len(dong), len(dong), len(dong), (11, 13, 14))
    fit(ws, (6, 12, 12, 12, 12, 16, 42, 28, 10, 12, 16, 12, 14, 16, 18, 16, 36))


def dien_nld(ws, h, nld, qtt):
    xoa_mau_dong(ws)
    ws["A2"] = tieu_dn(h)
    to_tnr(ws["A2"], bold=True, size=11)
    r = 6
    cam_ket = 0
    nld_sorted = sorted(nld, key=lambda x: (x.get("Nam") or 0, 0 if x.get("Nguon_BK") == "05-1" else 1, x.get("Ho_ten") or ""))
    for i, x in enumerate(nld_sorted, 1):
        de_xuat, ly_do = "Không", ""
        if x.get("Nguon_BK") == "05-2" and x.get("Co_trich_10") == "Không":
            de_xuat, ly_do = "Có", "Nguồn 05-2 nhưng không trích 10% -> kiểm tra cam kết"
            cam_ket += 1
        dien_dong(ws, r, (
            i, x.get("Nam"), x.get("Ho_ten"), x.get("CCCD"), x.get("MST_CN"), x.get("Nguon_BK"),
            x.get("Loai_thu_nhap"), x.get("Tong_TNCT") if x.get("Tong_TNCT") not in (None,) else None,
            x.get("Thue_da_KT") if x.get("Thue_da_KT") not in (None,) else None,
            x.get("Co_trich_10"), None, None, de_xuat, ly_do, None, x.get("Ghi_chu"), x.get("File_nguon"),
        ), tien=(8, 9))
        r += 1
    if nld:
        r += 1
    o = ws.cell(r, 1, "CHỈ TIÊU QTT 05/QTT-TNCN (không phải dòng người)")
    to_tnr(o, bold=True)
    r += 1
    for x in qtt:
        dien_dong(ws, r, (
            None, x["Nam"], "QTT 05/QTT-TNCN", None, None, "QTT",
            x.get("Ghi_chu"), x.get("Tong_TNCT"), x.get("Thue_da_KT"),
            None, None, None, None, None, None, f"Số LĐ tờ khai ct16 = {x.get('So_LD')}", x.get("File_nguon"),
        ), tien=(8, 9))
        r += 1
    r += 1
    note = (f"QUY TẮC: Nguồn = 05-1 theo HĐLĐ. Nguồn = 05-2: nếu không trích 10% thì Đề xuất kiểm tra cam kết = Có. "
            f"File này: {len(nld)} dòng NLĐ; số dòng đề xuất kiểm tra cam kết = {cam_ket}.")
    o = ws.cell(r, 1, note)
    to_tnr(o)
    fit(ws, (6, 10, 28, 16, 16, 16, 36, 16, 16, 16, 12, 16, 16, 40, 16, 36, 40))
    return cam_ket


def dien_tom_tat(ws, h, hd_m, hd_b, bk_m, bk_b, nld, qtt, cam_ket, n_ok_m, n_ok_b):
    ws["A2"] = tieu_dn(h)
    to_tnr(ws["A2"], bold=True, size=11)
    nam_bk = sorted({x["ngay"].year for x in bk_m + bk_b})
    nam_hd = sorted({x["ngay"].year for x in hd_m + hd_b})
    thieu_bk = [y for y in h.ky if y not in nam_bk]
    thieu_nld_pl = not nld
    nam_qtt = sorted({x["Nam"] for x in qtt})
    thieu_qtt = [y for y in h.ky if y not in nam_qtt]

    def o(r, d, e, f):
        ws.cell(r, 4, d)
        to_tnr(ws.cell(r, 4))
        ws.cell(r, 5, e)
        to_tnr(ws.cell(r, 5), bold=True)
        ws.cell(r, 6, f)
        to_tnr(ws.cell(r, 6))

    o(6, len(hd_m), "Đủ" if hd_m else "Thiếu",
      f"Hợp lệ {n_ok_m}/{len(hd_m)}; năm {nam_hd}; hủy/thay thế ghi cột S, không cộng tổng")
    o(7, len(hd_b), "Đủ" if hd_b else "Thiếu",
      f"Hợp lệ {n_ok_b}/{len(hd_b)}; năm {nam_hd}")
    st_bk = "Thiếu" if not bk_m else ("Mỏng" if thieu_bk else "Đủ")
    o(8, len(bk_m), st_bk, f"Đã lọc dòng Tổng cộng. Có năm {nam_bk}. Thiếu năm {thieu_bk or 'không'}.")
    st_bk2 = "Thiếu" if not bk_b else ("Mỏng" if thieu_bk else "Đủ")
    o(9, len(bk_b), st_bk2, f"Đã lọc dòng Tổng cộng. Có năm {nam_bk}. Thiếu năm {thieu_bk or 'không'}.")
    o(10, len(nld), "Thiếu" if thieu_nld_pl else "Đủ",
      f"XML QTT năm {nam_qtt or 'không'}; thiếu QTT {thieu_qtt or 'không'}; không có PL 05-1/05-2" if thieu_nld_pl
      else "Đã gắn nguồn 05-1/05-2")
    o(11, cam_ket, "Không có" if cam_ket == 0 else "Có - cần kiểm tra cam kết",
      "Không có dòng 05-2" if thieu_nld_pl else f"Lọc Đề xuất kiểm tra cam kết = Có ({cam_ket} dòng)")
    ket = "Yêu cầu bổ sung trước khi phân tích" if thieu_nld_pl or not hd_m or not bk_m else "Đủ điều kiện chạy phân tích đầu vào 02"
    ws["A13"] = (f"Kết luận: [x] {ket} | HĐĐT MV {len(hd_m)}/{len(hd_b)} | BK {len(bk_m)}/{len(bk_b)} | "
                 f"NLĐ {len(nld)} | Đề xuất cam kết {cam_ket}")
    to_tnr(ws["A13"], bold=True)


def main(argv):
    h = N.HoSo(argv[0])
    h.kiem_dung_ho_so()
    ky = f"{h.ky[0]}-{h.ky[-1]}"
    dich = h.kq / "cau-thanh" / f"02_Tong_hop_dau_vao_HDDT_BangKe_NLD_{h.mst}_{ky}.xlsx"
    if dich.exists():
        dich = dich.with_name(f"{dich.stem}_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
    p_mua, p_ban = h.tep("hddt_mua", bat_buoc=True), h.tep("hddt_ban", bat_buoc=True)
    hd_m = doc_hddt_day_du(p_mua, h.ky, ban_ra=False)
    hd_b = doc_hddt_day_du(p_ban, h.ky, ban_ra=True)
    p_bk = h.tep("bang_ke")
    if p_bk:
        bk_m, bk_b = doc_bk_chuan(p_bk, h.ky, False), doc_bk_chuan(p_bk, h.ky, True)
    else:
        bk_m = bk_b = []
        h.thieu.append("bang_ke")
    ds = K1.xml_to_khai(h)
    _r3, _r4, r5 = K1.in03_04_05(h, ds)
    nld = [x for x in r5 if x.get("Loai_dong") == "NLD"]
    qtt = [x for x in r5 if x.get("Loai_dong") == "QTT"]
    shutil.copy2(tim_mau(), dich)
    wb = openpyxl.load_workbook(dich)
    n_ok_m = dien_hddt(wb["HDDT_Mua_vao"], h, hd_m, True)
    n_ok_b = dien_hddt(wb["HDDT_Ban_ra"], h, hd_b, False)
    dien_bk(wb["Bang_ke_Mua_vao"], h, bk_m)
    dien_bk(wb["Bang_ke_Ban_ra"], h, bk_b)
    cam_ket = dien_nld(wb["Tong_hop_NLD"], h, nld, qtt)
    dien_tom_tat(wb["Tom_tat_kiem_tra"], h, hd_m, hd_b, bk_m, bk_b, nld, qtt, cam_ket, n_ok_m, n_ok_b)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = True
        for row in ws.iter_rows():
            for c in row:
                if c.font and c.font.name != "Times New Roman":
                    c.font = Font(name="Times New Roman", size=c.font.size or 10, bold=c.font.bold, italic=c.font.italic)
    dich.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dich)
    vault = BRAIN / "ket-qua" / f"{Path(h.goc).name}" / "cau-thanh"
    vault.mkdir(parents=True, exist_ok=True)
    sao = vault / dich.name
    shutil.copy2(dich, sao)
    print("tệp:", dich)
    print("sao vault:", sao)
    print("HĐĐT mua", len(hd_m), "hợp lệ", n_ok_m, "| bán", len(hd_b), "hợp lệ", n_ok_b)
    print("Bảng kê mua", len(bk_m), "| bán", len(bk_b))
    print("NLĐ", len(nld), "| QTT", [(x["Nam"], x.get("So_LD"), x.get("Tong_TNCT")) for x in qtt], "| cam kết", cam_ket)
    print("nguồn thiếu:", h.thieu or "không")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("python lap_mau_02.py <cau_hinh_ho_so.json>")
    main(sys.argv[1:])
