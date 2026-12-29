"""Lệnh 1: lập KQ1.1, KQ1.2, KQ1.3 cho MỘT hồ sơ theo cau_hinh_ho_so.json. Chỉ đọc nguồn; không phân tích rủi ro.

    python lap_kq1.py <cau_hinh_ho_so.json> --ver v2

Không ghi đè bản đã có. Nguồn không bóc được thì để trống và ghi rõ, không điền 0.
"""
import argparse
import collections
import datetime as dt
import hashlib
import json
import logging
import re
import shutil
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles import Font

sys.dont_write_bytecode = True
BRAIN = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(BRAIN / "skills" / "phan-tich-ho-so-thue" / "scripts" / "bo_dung"))
sys.path.insert(0, str(BRAIN / "skills" / "phan-tich-ho-so-thue" / "engine"))
import nguon as N  # noqa: E402
from ingest.xml_tkhai import parse_xml  # noqa: E402
from nkc import doc_nkc  # noqa: E402

tv = N.tv
MAU = BRAIN / "thu-muc-mau-ho-so-doanh-nghiep" / "MAU_FILE_TONG_HOP"
FONT = Font(name="Times New Roman", size=11)
BO_QUA = ("0. BIEN BAN", "4. KET QUA", "SO SACH")
TEN_IN = {"IN01": "HĐĐT mua vào, bán ra", "IN02": "Bảng kê công ty", "IN03": "Tờ khai GTGT", "IN04": "BCTC và quyết toán TNDN", "IN05": "Thuế TNCN, người lao động",
          "IN06": "Quyết toán, tờ khai TNCN", "IN07": "Cảnh báo rủi ro, trạng thái NNT", "IN08": "Sổ kế toán tổng hợp", "IN09": "Kho, giá thành",
          "IN10": "Chi tiền mặt", "IN11": "Sao kê ngân hàng", "IN12": "Giao dịch liên kết", "IN13": "Sổ 511, 632", "IN14": "Nghĩa vụ, tuân thủ (TMS)"}


def ma_in(rel):
    r = rel.replace("\\", "/").lower()
    ten = r.rsplit("/", 1)[-1]
    if r.startswith("1.") and "/1.1" in r:
        if "gtgt" in ten or ten.startswith("to_khai_"):
            return "IN03"
        if "bctc" in ten or "tndn" in ten:
            return "IN04"
        if "tncn" in ten:
            return "IN05"
        return "Khác"
    if "/1.2" in r:
        return "IN01"
    if "/1.3" in r:
        return "IN14"
    if "/1.4" in r:
        return "IN05"
    if "/2.5" in r:
        return "IN02"
    if "/2.1" in r:
        if any(k in r for k in ("tk111", "tien_mat", "quy tm", "quy_tm", "so quy", "phieu chi", "phieu_chi")):
            return "IN10"
        if "tk511" in ten or "tk632" in ten or "so_chi_tiet_ban_hang" in ten:
            return "IN13"
        return "IN08"
    if "/2.2" in r:
        return "IN09"
    if "/2.3" in r:  # sổ tiền gửi của công ty không phải sao kê ngân hàng
        return "IN11" if any(k in r for k in ("sao kê", "sao ke", "sao_ke", "saoke", "statement")) else "IN08"
    if "/2.4" in r:
        return "IN08" if "tk214" in ten else "Khác"
    if "/3.1" in r or "/3.2" in r:
        return "IN07"
    return "Khác"


def loai_nguon(rel):
    return "CQT" if rel.startswith("1.") else "DN" if rel.startswith("2.") else "Tra cứu, bổ sung" if rel.startswith("3.") else "Khác"


def cong_thuc_in05(rows, dau=3):
    """Thêm công thức tỷ lệ khấu trừ (K), đề xuất khấu trừ cam kết (M), trùng CCCD (O) cho dòng NLD; dòng dữ liệu bắt đầu ở hàng `dau`."""
    cuoi = dau + len(rows) - 1
    ra = []
    for i, r in enumerate(rows, dau):
        if r.get("Loai_dong") == "NLD":
            r = dict(r, Ty_le_KT_thuc_te=f'=IF(OR(H{i}="",H{i}=0),"",I{i}/H{i})',
                     De_xuat_KT_cam_ket=f'=IF(F{i}="","",IF(AND(F{i}="05-2",J{i}="Không"),"Có","Không"))',
                     Trung_CCCD=f'=IF(D{i}="","",IF(COUNTIFS($D${dau}:$D${cuoi},D{i},$B${dau}:$B${cuoi},B{i})>1,"Có","Không"))')
        ra.append(r)
    return ra


def ghi_bang(ws, header_row, rows):
    cot = {str(ws.cell(header_row, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(header_row, c).value not in (None, "")}
    if ws.max_row > header_row:
        ws.delete_rows(header_row + 1, ws.max_row - header_row)
    for i, row in enumerate(rows, header_row + 1):
        for k, v in row.items():
            c = cot.get(k)
            if c is None or v is None:
                continue
            if isinstance(v, str) and v.startswith("#"):  # ô lỗi công thức của tệp nguồn: ghi thành chữ, không để Excel hiểu là lỗi
                v = f"Lỗi ở tệp nguồn: {v}"
            o = ws.cell(i, c, v)
            o.font = FONT
            if isinstance(v, (dt.date, dt.datetime)):
                o.number_format = "dd/mm/yyyy"
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                o.number_format = "#,##0" if float(v).is_integer() else "#,##0.00"


def thay(ws, mapping):
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                s = c.value
                for k, v in mapping.items():
                    s = s.replace(k, v)
                if s != c.value:
                    c.value = s


def dien_nhan(ws, cap, trong=10):
    """Ô nhãn trong vài dòng đầu: ghi giá trị vào ô bên phải."""
    for row in ws.iter_rows(max_row=trong):
        for c in row:
            if isinstance(c.value, str):
                for nhan, v in cap.items():
                    if c.value.strip().rstrip(":") == nhan:
                        for j in range(c.column + 1, ws.max_column + 2):
                            o = ws.cell(c.row, j)
                            if type(o).__name__ != "MergedCell":
                                o.value, o.font = v, FONT
                                break


# ------------------------------------------------------------------ bóc nguồn
def manifest(h):
    ra, da_thay = [], {}
    for p in sorted(h.goc.rglob("*")):
        rel = p.relative_to(h.goc).as_posix()
        if not p.is_file() or p.name.startswith("~$") or rel.startswith(BO_QUA):
            continue
        bam = hashlib.sha256(p.read_bytes()).hexdigest()
        trung = da_thay.setdefault(bam, rel)
        ra.append(dict(Ma_nguon=f"N{len(ra)+1:03d}", Ma_IN=ma_in(rel), Loai_nguon=loai_nguon(rel), Dinh_dang=p.suffix.lower().lstrip("."),
                       Ngay_nhan=dt.date.fromtimestamp(p.stat().st_mtime), Ma_bam=bam, Ban_bo_sung="Có" if "bo sung" in rel.lower() else "Không",
                       Xu_ly_nguon="Đã ghi nhận", Ghi_chu=f"Trùng nội dung với {trung.rsplit('/', 1)[-1]}" if trung != rel else "", File_nguon=rel))
    return ra


_log = logging.getLogger(__name__)
_VND = {"", "0", "none", "vnd", "vnđ", "đ", "đồng"}  # "0"/rỗng: file HĐĐT không ghi đơn vị, coi là VND


def ty_gia_vnd(dvt, tg):
    """Tỷ giá quy đổi dòng HĐĐT sang VND. HĐ VND (hoặc không ghi đơn vị) là 1. HĐ ngoại tệ lấy Tỷ giá cùng dòng.
    Thiếu tỷ giá thì giữ nguyên số tiền và ghi cảnh báo, không đoán."""
    if tv.chuan(dvt) in _VND:
        return 1.0
    rate = tv.so_tien(tg)
    if rate > 0:
        return rate
    _log.warning("HĐĐT ngoại tệ %r không có tỷ giá, giữ nguyên số tiền, cần kiểm tra", dvt)
    return 1.0


def in01(h):
    ra = []
    # HĐ ghi USD nhưng số tiền là VND, người dùng đã xác nhận: khai trong cau_hinh "hoa_don_vnd_ghi_usd" (chieu, so, mst_nguoi_ban)
    vnd_ghi_usd = {(x["chieu"], str(x["so"]).strip(), tv.mst(x["mst_nguoi_ban"])) for x in h.cfg.get("hoa_don_vnd_ghi_usd", [])}
    for key in ("hddt_mua", "hddt_ban"):
        p = h.tep(key, bat_buoc=True)
        chieu = "MUA" if key == "hddt_mua" else "BAN"
        sheets = tv.cac_sheet(p)
        can = ("bán ra", "ban ra") if chieu == "BAN" else ("mua vào", "mua vao")  # một tệp gồm cả hai chiều
        rows = next((r for t, r in sheets if len(sheets) > 1 and tv.chuan(t) in can), sheets[0][1])
        i = tv.dong_tieu_de(rows, "Số hóa đơn")
        cot = {}
        for j, v in enumerate(rows[i]):
            cot.setdefault(str(v).strip(), j)
        for r in rows[i + 1:]:
            def g(*ten):
                for t in ten:
                    for k, j in cot.items():
                        if k.startswith(t):
                            return r[j]
                return ""
            ngay = tv.ngay(g("Ngày lập"))
            if not ngay or ngay.year not in h.ky:
                continue
            mst_dt = tv.mst(g("MST người bán" if chieu == "MUA" else "MST người mua"))
            tt = g("Tình trạng", "Trạng thái")
            ty = ty_gia_vnd(g("Đơn vị tiền tệ"), g("Tỷ giá"))  # HĐ ngoại tệ quy đổi sang VND theo tỷ giá cùng dòng
            if (chieu, tv.chu(g("Số hóa đơn")), tv.mst(g("MST người bán"))) in vnd_ghi_usd:
                ty = 1.0  # cấu hình: HĐ đã xác nhận là VND dù ghi USD
            ra.append(dict(Chieu=chieu, Nam=ngay.year, Quy=(ngay.month - 1) // 3 + 1, Thang=ngay.month, Ky_hieu_HD=g("Ký hiệu HĐ"), So_HD=tv.chu(g("Số hóa đơn")),
                           Ngay_HD=ngay, MST_NB=tv.chu(g("MST người bán")), Ten_NB=g("Tên người bán"), MST_NM=tv.chu(g("MST người mua")), Ten_NM=g("Tên người mua"),
                           MST_DoiTac_chuan=mst_dt, Mat_hang=g("Mặt hàng"), DVT=g("Đơn vị tính"),
                           GT_chua_thue=round(tv.so_tien(g("Tiền chưa thuế", "Tổng tiền chưa thuế")) * ty),
                           Thue_GTGT=round(tv.so_tien(g("Tiền thuế", "Tổng tiền thuế")) * ty),
                           Tong_TT=round(tv.so_tien(g("Tổng thanh toán", "Tổng tiền thanh toán")) * ty), Ty_gia_QD=ty, Trang_thai_HD=tv.chu(tt),
                           Tinh_vao_tong="Không (đã thay thế hoặc hủy)" if tv.hoa_don_bi_loai(tt) else "Có",
                           Khoa_DC=f"{g('Ký hiệu HĐ')}|{tv.chu(g('Số hóa đơn'))}|{mst_dt}", File_nguon=p.name))
    return ra


def in02(h):
    ps = h.tep("bang_ke", nhieu=True)
    ra = []
    for ban, chieu in ((False, "MUA"), (True, "BAN")):
        for x in tv.doc_bang_ke(ps, h.ky, ban) if ps else []:
            ra.append(dict(Chieu=chieu, Nam=x["ngay"].year, Quy=(x["ngay"].month - 1) // 3 + 1, Thang=x["ngay"].month, So_HD=x["so"], Ngay_HD=x["ngay"],
                           MST_goc=x["mst"], MST_chuan=x["mst"].zfill(10) if len(x["mst"]) == 9 else x["mst"], Ten_DoiTac=x.get("ten"), Mat_hang=x.get("hang"),
                           GT_chua_thue=x["gt"], Thue_GTGT=x["thue"], Tong_tien=x["gt"] + x["thue"], Da_loc_tong_cong="Có", Tinh_vao_tong="Có",
                           File_nguon=f"Bảng kê {chieu} {x['ngay'].year}"))
    return ra


def xml_to_khai(h):
    ds = {}
    for p in h.tep("to_khai_xml", nhieu=True, bat_buoc=True):
        t = parse_xml(p)
        if t is not None:
            ds.setdefault(hashlib.sha256(p.read_bytes()).hexdigest(), (t, p.name))
    return list(ds.values())


def nam_cua(t):
    m = re.search(r"20\d\d", str(t.nam or t.ky))
    return int(m[0]) if m else 0


def _so(x):
    try:
        return float(str(x).replace(",", ""))
    except (TypeError, ValueError):
        return 0.0


def nld_tncn(goc):
    """Quyết toán 05/QTT-TNCN (gốc XML, mã 953 TT80 hoặc 395 TT92): (chỉ tiêu tờ khai chính chuẩn hóa theo mã 953, dòng IN05 loại NLD)."""
    tag = lambda e: e.tag.split("}")[-1]  # noqa: E731
    ma_tk = next(((e.text or "").strip() for e in goc.iter() if tag(e) == "maTKhai" and e.text), "953")
    tt92 = ma_tk == "395"
    chinh = next((e for e in goc.iter() if tag(e) == "CTieuTKhaiChinh"), None)
    m = {tag(x): x.text for x in chinh.iter() if len(x) == 0} if chinh is not None else {}
    if tt92 and m:
        m = dict(m, ct16=m.get("ct21"), ct23=m.get("ct28"), ct31=m.get("ct33"), ct35=m.get("ct24"), ct38=m.get("ct32"), ct40=m.get("ct45"))
    ra = []
    for pl, bk in (("PLuc_05_1_BK_QTT", "05-1"), ("PLuc_05_2_BK_QTT", "05-2")):
        for p in (e for e in goc.iter() if tag(e) == pl):
            for e in (x for x in p.iter() if tag(x) == "BKeCTietCNhan"):
                v = {tag(x): (x.text or "").strip() for x in e.iter() if len(x) == 0}
                if not v.get("ct07"):
                    continue
                r = dict(Loai_dong="NLD", Ho_ten=v["ct07"], MST_CN=v.get("ct08") or None, CCCD=v.get("ct09") or None, Nguon_BK=bk)
                if bk == "05-1":
                    if tt92:
                        tnct, thue, bh = _so(v.get("ct11")), _so(v.get("ct21")), _so(v.get("ct17"))
                        gt = sum(_so(v.get(k)) for k in ("ct15", "ct16", "ct17", "ct18"))
                        tntt, pn, uq = _so(v.get("ct20")), _so(v.get("ct24")), v.get("ct10") in ("1", "true")
                    else:
                        tnct, thue, bh = _so(v.get("ct12")), _so(v.get("ct22")), _so(v.get("ct19"))
                        gt = sum(_so(v.get(k)) for k in ("ct17", "ct18", "ct19", "ct20"))
                        tntt, pn, uq = _so(v.get("ct21")), _so(v.get("ct26")), v.get("ct10") == "1"
                    r.update(Loai_thu_nhap="Tiền lương, tiền công (HĐLĐ từ 3 tháng)", Tong_TNCT=tnct, Thue_da_KT=thue, BH_duoc_tru=bh,
                             Co_trich_10="Không áp dụng (05-1)", Co_HDLD="Có", Ca_nhan_cu_tru="Có",
                             Tong_giam_tru=gt, TN_tinh_thue=tntt, Thue_con_phai_nop=pn,
                             Ghi_chu="Ủy quyền quyết toán thay" if uq else None)
                else:
                    thue = _so(v.get("ct15"))
                    r.update(Loai_thu_nhap="Không HĐLĐ hoặc HĐLĐ dưới 3 tháng", Tong_TNCT=_so(v.get("ct11")), Thue_da_KT=thue,
                             BH_duoc_tru=0.0, Co_trich_10="Có" if thue else "Không", Co_HDLD="Không")
                ra.append(r)
    return m, ra


def in03_04_05(h, ds):
    r3, r4, r5 = [], [], []
    nld_nam = {}
    duong = {p.name: p for p in h.tep("to_khai_xml", nhieu=True, bat_buoc=True)}
    moi = {}
    for t, ten in ds:
        k = (t.loai, str(t.nam), str(t.ky))
        cand = (int(t.so_lan or 0), ten)
        if k not in moi or cand > moi[k]:
            moi[k] = cand
    for t, ten in ds:
        if nam_cua(t) not in h.ky:
            continue
        hieu_luc = "Có" if (int(t.so_lan or 0), ten) == moi[(t.loai, str(t.nam), str(t.ky))] else "Không"
        if t.loai == "gtgt":
            r = dict(Nam=nam_cua(t), Ky=t.ky, Loai_TK="C (chính thức)" if t.loai_tkhai == "C" else "B (bổ sung)", Lan_BS=t.so_lan, La_ban_hieu_luc=hieu_luc, File_nguon=ten)
            r.update({"ct" + str(k): v for k, v in t.chi_tieu.items()})
            r3.append(r)
        elif t.loai == "bctc":
            for bao_cao, dl in (("CDKT", t.bctc_cdkt_cuoi), ("KQKD", t.bctc_kqkd)):
                for ma, v in dl.items():
                    r4.append(dict(Nam=nam_cua(t), Bao_cao=bao_cao, Ma_so=ma, So_nam_nay=v,
                                   So_nam_truoc=t.bctc_cdkt_dau.get(ma) if bao_cao == "CDKT" else None, Che_do_KT=h.cfg.get("che_do", ""), File_nguon=ten))
        elif t.loai == "tndn":
            for ma, v in t.chi_tieu.items():
                r4.append(dict(Nam=nam_cua(t), Bao_cao=f"TNDN (QTT){'' if hieu_luc == 'Có' else ' - bản bị thay thế'}", Ma_so=ma, So_nam_nay=v, File_nguon=ten))
        elif t.loai == "tncn":
            y = nam_cua(t)
            try:
                m, nld = nld_tncn(ET.parse(duong[ten]).getroot())
            except (KeyError, ET.ParseError):
                m, nld = {}, []
            ban = f"{'bản hiệu lực' if hieu_luc == 'Có' else 'bản bị thay thế'}, {'lần đầu' if not int(t.so_lan or 0) else f'bổ sung lần {t.so_lan}'}"
            r5.append(dict(Loai_dong="QTT", Nam=y, Mau_TK="05/QTT-TNCN", So_LD=_so(m.get("ct16")) if m else None, Tong_TNCT=_so(m.get("ct23")) if m else None,
                           Thue_da_KT=_so(m.get("ct31")) if m else None, So_nguoi_UQ=_so(m.get("ct35")) if m else None,
                           Thue_con_phai_nop=_so(m.get("ct40")) if m else None,
                           Ghi_chu=f"{ban}; {len(nld)} người trên phụ lục" + ("" if hieu_luc == "Có" else ", không đưa vào danh sách"), File_nguon=ten))
            if hieu_luc == "Có":
                nld_nam[y] = [dict(r, Nam=y, File_nguon=ten) for r in nld]
    r5.sort(key=lambda x: (x["Nam"], x["Ghi_chu"]))
    for y in sorted(nld_nam):
        r5.extend(nld_nam[y])
    return (sorted(r3, key=lambda x: (x["Nam"], str(x["Ky"]), int(x["Lan_BS"] or 0))), r4, r5)


def in14(h):
    ra = []
    for p in sorted(h.goc.glob("1.*/1.3*/*")):
        if p.suffix.lower() in (".xlsx", ".xls"):
            try:
                sheets = tv.cac_sheet(p)
            except Exception as e:
                ra.append(dict(MST=h.mst, Loai_ban_ghi=p.stem[:60], Noi_dung=f"Chưa đọc được: {type(e).__name__}", File_nguon=p.name))
                continue
            for ten, rows in sheets:
                for r in rows[:400]:
                    chu = " | ".join(tv.chu(x) for x in r if x not in (None, ""))
                    if chu:
                        ra.append(dict(MST=h.mst, Loai_ban_ghi=p.stem[:60], Noi_dung=chu[:300], File_nguon=f"{p.name} [{ten}]"))
    return ra


def tu_so(h):
    """IN08 (phát sinh theo tháng), IN09 (tồn kho), IN10 (chi tiền mặt), IN13 (511, 632) từ nhật ký chung và XNT."""
    r8, r9, r10, r13, loi = [], [], [], [], []
    for y in h.ky:
        p = h.tep("nkc", y)
        if p:
            k = [l for l in doc_nkc(p) if l["gs"].year == y]
            g = collections.defaultdict(lambda: [0, 0])
            for l in k:
                g[(l["gs"].month, l["tk"][:3])][0] += l["no"]
                g[(l["gs"].month, l["tk"][:3])][1] += l["co"]
                if l["tk"].startswith("111") and l["co"]:
                    r10.append(dict(Ngay_CT=l["gs"], Nam=y, So_phieu_chi=l["ct"], TK_doi_ung=l["du"], Dien_giai=l["dg"], So_tien=l["co"], File_nguon=p.name))
                if l["tk"].startswith(("511", "632")):
                    r13.append(dict(Nam=y, Thang=l["gs"].month, Ngay_CT=l["gs"], So_CT=l["ct"], TK=l["tk"], TK_doi_ung=l["du"], Dien_giai=l["dg"],
                                    PS_Co=l["co"] or None, PS_No=l["no"] or None, File_nguon=p.name))
            r8 += [dict(Nam=y, Thang=t, TK=tk, PS_No=v[0], PS_Co=v[1], Nguon_so="NKC", File_nguon=p.name) for (t, tk), v in sorted(g.items())]
        p = h.tep("ton_kho", y)
        if p:
            _, tong = tv.doc_ton_kho(p)
            if tong:
                r9.append(dict(Nam=y, Nhom_hang="Tổng cộng", Ton_DK_SL=tong[0], Ton_DK_TT=tong[1], Nhap_SL=tong[2], Nhap_TT=tong[3], Xuat_SL=tong[4],
                               Xuat_TT=tong[5], Ton_CK_SL=tong[6], Ton_CK_TT=tong[7], File_nguon=p.name))
    return r8, r9, r10, r13


def tra_canh_bao(h):
    """NNT trong F0, F1 (bên mua), sổ Công an (N03). Trả câu kết quả; không thấy nguồn thì nói rõ."""
    ng = h.cfg.get("nguon_rui_ro", {})
    ra = []

    def msts(v):
        return {tv.mst(x).zfill(10) if len(tv.mst(x)) in (9, 12) else tv.mst(x) for x in re.findall(r"\d{9,10}(?:\s*-?\s*\d{3})?", tv.chu(v))}

    p = Path(ng.get("cvcbrr", ""))
    if p.is_file():
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        for sheet, cot in (("F0", 1), ("F1", 8)):
            n = sum(1 for r in wb[sheet].iter_rows(min_row=8, values_only=True) if len(r) > cot and h.mst in msts(r[cot]))
            ra.append(f"{sheet}: {'CÓ ' + str(n) + ' dòng' if n else 'không có'}")
        wb.close()
        ra.append(f"sổ cảnh báo sửa ngày {dt.date.fromtimestamp(p.stat().st_mtime):%d/%m/%Y}")
    else:
        ra.append("F0, F1: CHƯA TRA (không có sổ cảnh báo)")
    p = Path(ng.get("cong_an", ""))
    if p.is_file():
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        n = 0
        for sheet, cots in (("NHAP_HO_SO", (9,)), ("XL KET LUAN", (9, 11))):
            n += sum(1 for r in wb[sheet].iter_rows(min_row=5, values_only=True) for c in cots if c < len(r) and h.mst in msts(r[c]))
        wb.close()
        ra.append(f"sổ Công an: {'CÓ ' + str(n) + ' dòng' if n else 'không có'}")
    else:
        ra.append("sổ Công an: CHƯA TRA")
    return "NNT " + h.mst + " - " + "; ".join(ra)


# ------------------------------------------------------------------ ghi
def muc_ho_so(co):
    if not co.get("IN08") or not co.get("IN13"):
        return ("B" if co.get("IN02") or co.get("IN04") else "A"), "chưa đủ sổ kế toán và sổ 511, 632"
    if not co.get("IN09"):
        return "C", "có sổ kế toán, 511, 632; chưa có kho, giá thành"
    if not (co.get("IN10") and co.get("IN11")):
        return "D", "có sổ kế toán, kho; chưa đủ " + ("sao kê ngân hàng" if co.get("IN10") else "sổ tiền mặt, sao kê")
    return "E", "đủ sổ, kho, tiền mặt, sao kê"


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--ver", required=True)
    a = ap.parse_args(argv)
    h = N.HoSo(a.cau_hinh)
    h.kiem_dung_ho_so()
    ky, today = f"{h.ky[0]}-{h.ky[-1]}", dt.date.today().strftime("%d/%m/%Y")
    ten = {k: h.kq / f"{n}_{h.mst}_{ky}_{a.ver}.xlsx" for k, n in
           (("kq1_1", "KQ1.1_Kiem_ke_CQT"), ("kq1_2", "KQ1.2_Kiem_ke_ho_so_NNT"), ("kq1_3", "KQ1.3_Danh_gia_ho_so"))}
    co_san = [p.name for p in ten.values() if p.exists()]
    if co_san:
        raise SystemExit(f"Đã có tệp, chọn --ver khác: {co_san}")

    man = manifest(h)
    d1, d2 = in01(h), in02(h)
    d3, d4, d5 = in03_04_05(h, xml_to_khai(h))
    d14 = in14(h)
    d8, d9, d10, d13 = tu_so(h)
    canh_bao = tra_canh_bao(h)
    so_dong = dict(IN01=len(d1), IN02=len(d2), IN03=len(d3), IN04=len(d4), IN05=len(d5), IN08=len(d8), IN09=len(d9), IN10=len(d10), IN13=len(d13), IN14=len(d14))
    tep_in = collections.defaultdict(list)
    for m in man:
        tep_in[m["Ma_IN"]].append(m["File_nguon"].rsplit("/", 1)[-1])
    so_dong["IN07"] = len(tep_in.get("IN07", []))
    so_dong["IN11"] = len(tep_in.get("IN11", []))

    ky_hieu = {"[MST]": h.mst, "[KY]": ky, "[NGAY]": today, "v1": a.ver}
    for key, mau, sheets in (("kq1_1", "KQ1.1_Kiem_ke_CQT", {"IN00_Manifest": [m for m in man if m["Loai_nguon"] != "DN"], "IN01_HDDT": d1,
                                                          "IN03_ToKhai_GTGT": d3, "IN04_BCTC_TNDN": d4, "IN05_NLD_TNCN": d5, "IN14_TMS_Nghia_vu": d14}),
                             ("kq1_2", "KQ1.2_Kiem_ke_ho_so_NNT", {"IN00_Manifest": [m for m in man if m["Loai_nguon"] == "DN"], "IN02_BangKe": d2,
                                                                   "IN08_So_KeToan": d8, "IN09_Kho_GiaThanh": d9, "IN10_Chi_tien_mat": d10,
                                                                   "IN11_Sao_ke_NH": [], "IN12_GDLK": [], "IN13_So_511_632": d13})):
        shutil.copy(MAU / f"{mau}.xlsx", ten[key])
        wb = openpyxl.load_workbook(ten[key])
        for s, rows in sheets.items():
            thay(wb[s], ky_hieu)
            if s == "IN05_NLD_TNCN":
                rows = cong_thuc_in05(rows)
            ghi_bang(wb[s], 2, rows)
        wb.save(ten[key])

    # ---------- KQ1.3 ----------
    co = {k: v > 0 for k, v in so_dong.items()}
    muc, ly_do = muc_ho_so(co)
    mot_phan = {"IN05": "chỉ có tờ khai, chưa bóc danh sách người lao động", "IN07": "chỉ có danh bạ, chưa lập IN07 nhà cung cấp"}
    if any(x["Loai_dong"] == "NLD" for x in d5):
        mot_phan.pop("IN05")
    shutil.copy(MAU / "KQ1.3_Danh_gia_ho_so.xlsx", ten["kq1_3"])
    wb = openpyxl.load_workbook(ten["kq1_3"])
    # kỳ phủ thật của từng nguồn, không mặc định cả kỳ kiểm tra
    phu = {}
    for ma, ds_ in (("IN01", d1), ("IN02", d2), ("IN03", d3), ("IN04", d4), ("IN05", d5), ("IN08", d8), ("IN09", d9), ("IN10", d10), ("IN13", d13)):
        nam = sorted({int(x["Nam"]) for x in ds_ if str(x.get("Nam", "")).isdigit()})
        if nam:
            thieu_nam = [y for y in h.ky if y not in nam]
            phu[ma] = ", ".join(map(str, nam)) + (f" (thiếu {', '.join(map(str, thieu_nam))})" if thieu_nam else "")
    chung = {"Mã số thuế": h.mst, "Tên người nộp thuế": h.ten, "Kỳ kiểm tra": ky, "Phiên bản kết quả": a.ver, "Ngày chạy": today, "Mức hồ sơ (A–E)": muc}
    ws = wb["KQ1_Kiem_ke"]
    thay(ws, ky_hieu)
    dien_nhan(ws, chung)
    hang = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "STT")
    kiem_ke = []
    for i in range(1, 15):
        c = f"IN{i:02d}"
        n = so_dong.get(c, 0)
        muc_n = "Chưa nhận" if not n and not tep_in.get(c) else "Mỏng" if c in mot_phan or n < 12 and c not in ("IN09", "IN07") else "Đủ"
        kiem_ke.append({"STT": i, "Mã IN": c, "Loại hồ sơ": TEN_IN[c], "Tệp nguồn": "; ".join(sorted(tep_in.get(c, []))[:4]),
                        "Nguồn gốc": "DN" if c in ("IN02", "IN08", "IN09", "IN10", "IN11", "IN12", "IN13") else "CQT", "Kỳ phủ": phu.get(c, ky) if n else "",
                        "Số dòng thực": n or None, "Mức": muc_n, "Lý do mức": mot_phan.get(c, f"{n} dòng đã nạp" if n else "không có tệp"),
                        "Trạng thái chuẩn hóa": "Đã chuẩn hóa" if n and c not in mot_phan else "Chưa chuẩn hóa"})
    ghi_bang(ws, hang, kiem_ke)
    cuoi = ws.max_row + 2
    for dong in (f"Kết luận mức hồ sơ: {muc} ({ly_do}).", "Kiểm cảnh báo người nộp thuế: " + canh_bao + ". Kết quả tra cứu, chưa phải kết luận."):
        o = ws.cell(cuoi, 1, dong)
        o.font = Font(name="Times New Roman", size=11, bold=True)
        cuoi += 1

    ws = wb["KQ1_Kha_nang_phan_tich"]
    thay(ws, ky_hieu)
    dung_duoc = {k for k, v in co.items() if v and k not in mot_phan} | {"IN00"}  # IN00 là bảng kê tệp, luôn có
    dem, mo_khoa = collections.Counter(), collections.defaultdict(list)
    for r in range(10, ws.max_row + 1):
        ma, can = ws.cell(r, 1).value, ws.cell(r, 4).value
        if not ma or not re.fullmatch(r"[A-Z]{2}\d\d", str(ma)):
            continue
        codes = set(f"IN{x}" for x in re.findall(r"IN(\d\d)", str(can or "")))
        for x, y in re.findall(r"IN(\d\d)\s*[–-]\s*IN(\d\d)", str(can or "")):
            codes |= {f"IN{i:02d}" for i in range(int(x), int(y) + 1)}
        thieu = sorted(codes - dung_duoc)
        tt = "Chạy được ngay" if not thieu else "Chạy một phần" if codes - set(thieu) else "Bị chặn"
        dem[tt] += 1
        for c in thieu:
            mo_khoa[c].append(str(ma))
        for cot, v in ((8, tt), (9, "; ".join(thieu) or None), (11, ("Bổ sung " + ", ".join(thieu)) if thieu else None)):
            o = ws.cell(r, cot, v)
            o.font = FONT
    dien_nhan(ws, dict(chung, **{"Số quy tắc: Chạy ngay": dem["Chạy được ngay"], "Chạy một phần | Bị chặn": f"{dem['Chạy một phần']} | {dem['Bị chặn']}"}), 8)

    can_bo_sung = {"IN05": "Danh sách người lao động (phụ lục 05-1, 05-2), hợp đồng lao động, bảng lương", "IN11": "Sao kê ngân hàng có xác nhận, ủy nhiệm chi",
                   "IN12": "Phụ lục giao dịch liên kết (nếu có)", "IN07": "Sổ cảnh báo, danh bạ trạng thái (cơ quan thuế lập)", "IN06": "Tờ khai TNCN các quý",
                   "IN09": "Nhập xuất tồn, giá thành", "IN08": "Sổ kế toán", "IN13": "Sổ 511, 632", "IN02": "Bảng kê"}
    ds = [dict({"Ưu tiên": i, "Tên tài liệu / hồ sơ cần bổ sung": can_bo_sung.get(c, TEN_IN.get(c, c)), "Mã IN": c, "Số quy tắc mở khóa": len(q),
                "Danh sách quy tắc được mở khóa": ", ".join(q), "Căn cứ yêu cầu": "Từ khả năng chạy 80 quy tắc"})
          for i, (c, q) in enumerate(sorted(mo_khoa.items(), key=lambda x: -len(x[1])), 1)]
    if not h.nguon.get("so_mua"):
        ds.append({"Ưu tiên": len(ds) + 1, "Tên tài liệu / hồ sơ cần bổ sung": "Sổ chi tiết mua hàng (có số chứng từ, hóa đơn, người bán)", "Mã IN": "IN08",
                   "Căn cứ yêu cầu": "Cần để ghép chứng từ khi bóc tách chi phí"})
    ws = wb["KQ1_De_nghi_bo_sung"]
    thay(ws, ky_hieu)
    dien_nhan(ws, chung, 8)
    hang = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Ưu tiên")
    ghi_bang(ws, hang, ds)
    wb.save(ten["kq1_3"])

    cfg = json.loads(h.path.read_text(encoding="utf-8-sig"))
    cfg.setdefault("tep_ket_qua", {}).update({k: p.name for k, p in ten.items()})
    h.path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("tệp:", [p.name for p in ten.values()])
    print("số dòng:", so_dong, "| tệp trong manifest:", len(man), "| trùng nội dung:", sum(1 for m in man if m["Ghi_chu"]))
    print("mức:", muc, "-", ly_do)
    print("quy tắc:", dict(dem), "| đề nghị bổ sung:", [(x["Mã IN"], x.get("Số quy tắc mở khóa")) for x in ds])
    print(canh_bao)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
