"""Cân chứng từ theo cặp đối ứng và đối chiếu Nhật ký chung với Sổ cái. Chỉ đọc nguồn.

    python nkc.py <cau_hinh_ho_so.json>

Cấu hình cần nguon.nkc và nguon.so_cai (mẫu tên có {nam}). Xuất NKC_Doi_chieu_<MST>_<KY>.xlsx vào thư mục kết quả.
"""
import calendar
import datetime as dt
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "kiem-tra-cong-ho-so" / "scripts"))
import thu_vien as tv  # noqa: E402


def _nkc_hai_tang(p, rows, h):
    """Tiêu đề hai tầng ("Phát sinh" gồm "Nợ", "Có"; "Chứng từ" gồm "Ngày", "Số"). Ngày, số chứng từ chỉ ghi ở dòng đầu bút toán."""
    H, phu = rows[h], rows[h + 1]
    c_gs, c_tk, c_du = tv.cot(H, "Ngày ghi sổ", "Ngày, tháng ghi sổ"), tv.cot(H, "Tài khoản"), tv.cot(H, "TK đối ứng", "Tài khoản đối ứng")
    c_dg = tv.cot(H, "Diễn giải")
    c_so, c_no, c_co = (next((i for i, c in enumerate(phu) if tv.chuan(c) == t), None) for t in ("số", "nợ", "có"))
    thieu = [k for k, v in dict(gs=c_gs, tk=c_tk, du=c_du, dg=c_dg, ct=c_so, no=c_no, co=c_co).items() if v is None]
    if thieu:
        raise ValueError(f"{p.name}: không thấy cột {thieu} ở tiêu đề hai tầng")
    out, gs, ct = [], None, ""
    for i, r in enumerate(rows[h + 2:], h + 3):
        d = tv.ngay(r[c_gs])
        if d:
            gs, ct = d, tv.chu(r[c_so])
        tk = tv.chu(r[c_tk])
        if gs and tk:
            out.append(dict(dong=i, gs=gs, ct=ct, dg=tv.chu(r[c_dg]), tk=tk, du=tv.chu(r[c_du]),
                            no=round(tv.so_tien(r[c_no])), co=round(tv.so_tien(r[c_co]))))
    if not out:
        raise ValueError(f"{p.name}: đọc được tiêu đề nhưng không có dòng bút toán nào")
    return out


def _doi_ung_trong_chung_tu(ct):
    """Gán TK đối ứng cho các dòng một chứng từ khi sổ không ghi cột đối ứng: ưu tiên dòng phía kia cùng số tiền,
    không có thì dòng phía kia lớn nhất."""
    for x in ct:
        ben = [y for y in ct if (y["co"] if x["no"] else y["no"])]
        if not ben:
            continue
        tien = x["no"] or x["co"]
        cung = next((y for y in ben if (y["co"] or y["no"]) == tien), None)
        x["du"] = (cung or max(ben, key=lambda y: y["co"] or y["no"]))["tk"]
    return ct


def _nkc_s03a(p, rows, h):
    """Mẫu S03a-DN: dòng đầu chứng từ có ngày ghi sổ, số hiệu và tổng tiền; các dòng dưới chỉ có tài khoản và Nợ hoặc Có,
    không có cột đối ứng (cột 'Số hiệu TK đối ứng' thật ra là tài khoản của dòng)."""
    H, phu = rows[h], rows[h + 1]
    c_gs, c_dg = tv.cot(H, "Ngày tháng ghi sổ", "Ngày, tháng ghi sổ", "Ngày ghi sổ"), tv.cot(H, "Diễn giải")
    c_tk = tv.cot(H, "Số hiệu tk đối ứng", "Số hiệu tk đư", "Số hiệu tk")
    c_so = next((i for i, c in enumerate(phu) if tv.chuan(c) == "số hiệu"), None)
    c_no, c_co = (next((i for i, c in enumerate(phu) if tv.chuan(c) == t), None) for t in ("nợ", "có"))
    thieu = [k for k, v in dict(gs=c_gs, dg=c_dg, tk=c_tk, ct=c_so, no=c_no, co=c_co).items() if v is None]
    if thieu:
        raise ValueError(f"{p.name}: mẫu S03a thiếu cột {thieu}")
    out, ct, gs, so, dg = [], [], None, "", ""
    for i, r in enumerate(rows[h + 2:], h + 3):
        d = tv.ngay(r[c_gs]) if c_gs < len(r) else None
        if d:
            out += _doi_ung_trong_chung_tu(ct)
            ct, gs, so, dg = [], d, tv.chu(r[c_so]), tv.chu(r[c_dg])
            continue
        tk = tv.chu(r[c_tk]) if c_tk < len(r) else ""
        if gs and tk and re.fullmatch(r"\d{3,}\w*", tk):
            ct.append(dict(dong=i, gs=gs, ct=so, dg=dg or tv.chu(r[c_dg]), tk=tk, du="",  # dòng chi tiết chỉ ghi tên tài khoản
                           no=round(tv.so_tien(r[c_no])), co=round(tv.so_tien(r[c_co]))))
    out += _doi_ung_trong_chung_tu(ct)
    if not out:
        raise ValueError(f"{p.name}: đọc được tiêu đề S03a nhưng không có dòng bút toán nào")
    return out


def _la_s03a(H, phu):
    """Mẫu S03a-DN / S03A-DNN: không cột 'Tài khoản', có 'Số hiệu TK ĐƯ' (hoặc đối ứng) và dòng phụ Nợ/Có."""
    if tv.cot(H, "Tài khoản") is not None:
        return False
    if tv.cot(H, "Số hiệu tk đối ứng", "Số hiệu tk đư", "Số hiệu tk") is None:
        return False
    if not any(tv.chuan(c) == "nợ" for c in phu):
        return False
    return any("phát sinh" in tv.chuan(c) for c in H)


def _tk_ma(v):
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v).replace(".", "")
    return re.sub(r"\.0$", "", tv.chu(v)).replace(".", "")


def _nkc_tu_so_cai_sheets(p, sheets):
    """Workbook nhiều sheet sổ cái theo tài khoản ('111', '131', '154', '511', '632'...): tái lập dòng bút toán có đối ứng."""
    tk_sheets = [(t.strip(), rs) for t, rs in sheets if re.fullmatch(r"[1-9]\d{2,3}", t.strip())]
    if len(tk_sheets) < 5:
        return None
    # Sổ cái của một năm (năm trên tên tệp): dòng gõ nhầm năm được đưa về năm của sổ, giữ ngày gốc ở "ngay_goc".
    nam_tep = re.findall(r"(?<!\d)(20\d\d)(?!\d)", p.stem)
    nam = int(nam_tep[-1]) if len(nam_tep) == 1 else None
    out = []
    for tk, rows in tk_sheets:
        h = next((i for i, r in enumerate(rows[:15]) if any(tv.chuan(c) == "diễn giải" for c in r)), None)
        if h is None or h + 1 >= len(rows):
            continue
        H, phu = rows[h], rows[h + 1]
        c_dg = tv.cot(H, "Diễn giải")
        c_du = tv.cot(H, "TKĐƯ", "TKĐU", "TK đối ứng", "Tài khoản đối ứng")
        c_so = next((i for i, c in enumerate(phu) if tv.chuan(c) in ("số", "số hiệu")), None)
        c_ngay = next((i for i, c in enumerate(phu) if tv.chuan(c) == "ngày"), None)
        c_no = next((i for i, c in enumerate(phu) if tv.chuan(c) == "nợ"), None)
        c_co = next((i for i, c in enumerate(phu) if tv.chuan(c) == "có"), None)
        if None in (c_dg, c_du, c_ngay, c_no, c_co):
            continue
        sheet_rows = []
        for i, r in enumerate(rows[h + 2:], h + 3):
            d = tv.ngay_so(r[c_ngay]) if c_ngay < len(r) else None
            if not d:
                continue
            no = round(tv.so_tien(r[c_no])) if c_no < len(r) else 0
            co = round(tv.so_tien(r[c_co])) if c_co < len(r) else 0
            if not (no or co):
                continue
            goc = None
            if nam and d.year != nam:
                goc, d = d, d.replace(year=nam, day=min(d.day, calendar.monthrange(nam, d.month)[1]))
            ct = tv.chu(r[c_so]) if c_so is not None and c_so < len(r) and tv.chu(r[c_so]) else f"{tk}-{d:%m%d}"
            du = _tk_ma(r[c_du]) if c_du < len(r) else ""
            if du == tk and c_du + 1 < c_no and c_du + 1 < len(r) and _tk_ma(r[c_du + 1]):
                du = _tk_ma(r[c_du + 1])
            sheet_rows.append(dict(dong=i, gs=d, ct=ct, dg=tv.chu(r[c_dg]) if c_dg < len(r) else "", tk=tk, du=du, no=no, co=co, **({"ngay_goc": goc} if goc else {})))
        if tk.startswith("632") and sheet_rows and all(x["no"] >= x["co"] for x in sheet_rows if x["du"].startswith("911")) and any(x["du"].startswith("911") and x["no"] for x in sheet_rows):
            for x in sheet_rows:
                x["no"], x["co"] = x["co"], x["no"]
        out.extend(sheet_rows)
    co_154 = {(x["gs"], x["co"]) for x in out if x["tk"].startswith("154") and x["co"] and x["du"].startswith("632")}
    for x in out:
        if x["tk"] == "632" and x["du"] == "632" and x["no"] and (x["gs"], x["no"]) in co_154:
            x["du"] = "154"
    return out or None


def _nkc_tk_no_co_thanh_tien(p, sheets):
    """Mẫu SMART: sheet NKC, tiêu đề hai dòng 'Tài khoản' (Nợ, Có) + 'Thành tiền'. Mỗi dòng một cặp đối ứng."""
    rows = next((r for t, r in sheets if t.strip().upper() == "NKC"), None)
    if rows is None:
        return None
    gon = lambda x: " ".join(tv.chuan(x).split())
    h = next((i for i, r in enumerate(rows[:20])
              if any(gon(c) == "diễn giải" for c in r) and any("tài khoản" in gon(c) for c in r)), None)
    if h is None or h + 1 >= len(rows):
        return None
    H, phu = [gon(c) for c in rows[h]], [gon(c) for c in rows[h + 1]]
    if "nợ" not in phu or "có" not in phu:
        return None
    if not any("thành tiền" in c or "số tiền" in c for c in H):
        return None
    no, co = phu.index("nợ"), phu.index("có")
    tien = next(j for j, c in enumerate(H) if "thành tiền" in c or "số tiền" in c)
    dg = next(j for j, c in enumerate(H) if c == "diễn giải")
    so_idx = [j for j, c in enumerate(phu) if c == "số"]
    c_so = so_idx[0] if so_idx else 2
    out = []
    for i, r in enumerate(rows[h + 2:], h + 3):
        d = tv.ngay(r[0]) if r else None
        ct = tv.chu(r[c_so]) if c_so < len(r) else ""
        a, b = _tk_ma(r[no] if no < len(r) else ""), _tk_ma(r[co] if co < len(r) else "")
        so = round(tv.so_tien(r[tien]) if tien < len(r) and tv.la_so(r[tien]) else 0)
        if not (d and ct and a and b and so):
            continue
        chung = dict(dong=i, gs=d, ct=ct, dg=tv.chu(r[dg]) if dg < len(r) else "")
        out.append(dict(chung, tk=a, du=b, no=so, co=0))
        out.append(dict(chung, tk=b, du=a, no=0, co=so))
    return out or None


def _nkc_no_co_hai_cot(p, sheets):
    """Sổ kế toán lập trên Excel, sheet "NKC": mỗi dòng một cặp "TK NỢ | TK CÓ | Số tiền". Trả hai bút toán mỗi dòng."""
    rows = next((r for t, r in sheets if t.strip().upper() == "NKC"), None)
    if rows is None:
        return None
    gon = lambda x: " ".join(tv.chuan(x).split())
    h = next((i for i, r in enumerate(rows[:20]) if "tk nợ" in [gon(c) for c in r] and "tk có" in [gon(c) for c in r]), None)
    if h is None:
        return None
    H, tren = [gon(c) for c in rows[h]], [gon(c) for c in rows[h - 1]]
    no, co = H.index("tk nợ"), H.index("tk có")
    tien = next(j for j, c in enumerate(tren) if "số tiền" in c)
    dg = next(j for j, c in enumerate(tren) if c == "diễn giải")
    out = []
    for i, r in enumerate(rows[h + 1:], h + 2):
        v = r[0]
        d = dt.date(1899, 12, 30) + dt.timedelta(days=int(v)) if isinstance(v, float) and 30000 < v < 60000 else tv.ngay(v)
        ct, a, b, so = tv.chu(r[1]), tv.chu(r[no]), tv.chu(r[co]), round(tv.so_tien(r[tien]) if tv.la_so(r[tien]) else 0)
        if not (d and ct and a and b and so):
            continue
        chung = dict(dong=i, gs=d, ct=ct, dg=tv.chu(r[dg]))
        out.append(dict(chung, tk=a, du=b, no=so, co=0))
        out.append(dict(chung, tk=b, du=a, no=0, co=so))
    return out or None


_TIEU_DE_TK_TACH = {"ngày", "số chứng từ", "số ct", "chứng từ", "diễn giải", "mã tk", "nợ", "có"}


def _hang_tieu_de_tk_tach(rows, h):
    """Các hàng tiêu đề quanh hàng 'Diễn giải'. Sổ phần mềm mới để 'Mã TK' và 'NỢ/CÓ' hoặc cùng một hàng, hoặc hai hàng
    khác nhau tùy năm. Hàng dữ liệu bắt đầu sau hàng tiêu đề cuối cùng."""
    return [i for i in range(max(0, h - 1), min(len(rows), h + 2)) if any(tv.chuan(c) in _TIEU_DE_TK_TACH for c in rows[i])]


def _cot_tieu_de(hdr, ten):
    """Cột đầu tiên có tiêu đề đúng `ten` ở một trong các hàng tiêu đề."""
    for j in range(max(len(r) for r in hdr)):
        if any(j < len(r) and tv.chuan(r[j]) == ten for r in hdr):
            return j
    return None


def _la_ma_tk_tach(rows, h):
    """Sổ phần mềm mới (vd Pie Rich 2021-2025): cột 'Mã TK' (TK Nợ) đứng cạnh một cột không tiêu đề (TK Có), rồi cột
    'NỢ' và 'CÓ'. Mỗi dòng chỉ điền một bên, bên còn lại để trống."""
    hdr = [rows[i] for i in _hang_tieu_de_tk_tach(rows, h)]
    c_tk, c_no, c_co = _cot_tieu_de(hdr, "mã tk"), _cot_tieu_de(hdr, "nợ"), _cot_tieu_de(hdr, "có")
    return None not in (c_tk, c_no, c_co) and c_tk + 1 < c_no < c_co


def _nkc_ma_tk_tach(p, rows, h):
    """Cột: Ngày ghi sổ (chỉ ghi ở dòng đầu của mỗi ngày), Ngày, Số chứng từ (ghi ở mọi dòng), Diễn giải, Mã TK Nợ,
    Mã TK Có, Nợ, Có. Ngày được giữ từ dòng trên cho các dòng sau. Dòng không có số chứng từ (kết chuyển K/C) được
    nhóm theo ngày và diễn giải. Các dòng của cùng chứng từ được gom trên toàn sổ (không cần liền nhau), rồi gán TK
    đối ứng như mẫu S03a."""
    hdr_i = _hang_tieu_de_tk_tach(rows, h)
    hdr = [rows[i] for i in hdr_i]
    c_tk, c_no, c_co = _cot_tieu_de(hdr, "mã tk"), _cot_tieu_de(hdr, "nợ"), _cot_tieu_de(hdr, "có")
    c_dg = _cot_tieu_de(hdr, "diễn giải")
    c_ct = next((j for j in (_cot_tieu_de(hdr, "số chứng từ"), _cot_tieu_de(hdr, "số ct")) if j is not None), None)
    thieu = [k for k, v in dict(ct=c_ct, dg=c_dg, tk=c_tk, no=c_no, co=c_co).items() if v is None]
    if thieu:
        raise ValueError(f"{p.name}: sổ mã TK tách hai cột thiếu {thieu}")
    cot = lambda r, j: r[j] if j is not None and j < len(r) else None
    tien = lambda v: round(tv.so_tien(v)) if tv.la_so(v) else 0
    nhom, gs = {}, None
    for i in range(max(hdr_i) + 1, len(rows)):
        r = rows[i]
        d = tv.ngay(cot(r, 0)) or tv.ngay(cot(r, 1))
        if d:
            gs = d
        dg = tv.chu(cot(r, c_dg))
        ct = tv.chu(cot(r, c_ct)) or f"KCT {dg[:40]}"
        no, co = tien(cot(r, c_no)), tien(cot(r, c_co))
        if not (no or co) or (no and co):
            continue
        tk = tv.chu(cot(r, c_tk) if no else cot(r, c_tk + 1))
        if not (gs and tk):
            continue
        nhom.setdefault((gs, ct), []).append(dict(dong=i + 1, gs=gs, ct=ct, dg=dg, tk=tk, du="", no=no, co=co))
    out = []
    for dong in nhom.values():
        out += _doi_ung_trong_chung_tu(dong)
    if not out:
        raise ValueError(f"{p.name}: đọc được tiêu đề sổ mã TK tách nhưng không có dòng bút toán nào")
    return out


def doc_nkc(p):
    sheets = tv.cac_sheet(p)
    nhieu = _nkc_tu_so_cai_sheets(p, sheets)
    if nhieu is not None:
        return nhieu
    hai_cot = _nkc_no_co_hai_cot(p, sheets)
    if hai_cot is not None:
        return hai_cot
    thanh_tien = _nkc_tk_no_co_thanh_tien(p, sheets)
    if thanh_tien is not None:
        return thanh_tien
    rows = sheets[0][1]
    h = next(i for i, r in enumerate(rows[:20]) if any(tv.chuan(c) == "diễn giải" for c in r))
    H = rows[h]
    phu = rows[h + 1] if h + 1 < len(rows) else []
    if _la_ma_tk_tach(rows, h):
        return _nkc_ma_tk_tach(p, rows, h)
    if _la_s03a(H, phu):
        return _nkc_s03a(p, rows, h)
    if any(tv.chuan(c) == "phát sinh" for c in H) and any(tv.chuan(c) == "nợ" for c in rows[h + 1]):
        return _nkc_hai_tang(p, rows, h)
    c = dict(gs=tv.cot(H, "Ngày hạch toán", "Ngày, tháng ghi sổ"), ct=tv.cot(H, "Số chứng từ", "Số hiệu"), dg=tv.cot(H, "Diễn giải"),
             tk=tv.cot(H, "Tài khoản", "Số hiệu TK"), du=tv.cot(H, "TK đối ứng", "Tài khoản đối ứng"),
             no=tv.cot(H, "Phát sinh Nợ", "Nợ"), co=tv.cot(H, "Phát sinh Có", "Có"))
    thieu = [k for k, v in c.items() if v is None]
    if thieu:
        raise ValueError(f"{p.name}: không thấy cột {thieu}; tiêu đề: {[str(x) for x in H if x]}")
    out = []
    for i, r in enumerate(rows[h + 1:], h + 2):
        d, ct, tk = tv.ngay(r[c["gs"]]), tv.chu(r[c["ct"]]), tv.chu(r[c["tk"]])
        if d and ct and tk:
            out.append(dict(dong=i, gs=d, ct=ct, dg=tv.chu(r[c["dg"]]), tk=tk, du=tv.chu(r[c["du"]]),
                            no=round(tv.so_tien(r[c["no"]])), co=round(tv.so_tien(r[c["co"]]))))
    return out


def can_theo_cap(dong):
    """Trả danh sách dòng không tìm được dòng đối ứng (kể cả ở chứng từ khác) trong cùng ngày ghi sổ.

    Vòng 1: một dòng Nợ TK A (đối ứng B) khớp một dòng Có TK B (đối ứng A) cùng số tiền.
    Vòng 2: phần còn lại, tổng Nợ của cặp (A, B) trong ngày bằng tổng Có của cặp (B, A).
    """
    cho = defaultdict(list)
    for i, x in enumerate(dong):
        if x["co"]:
            cho[(x["gs"], x["du"], x["tk"], x["co"])].append(i)
    dung = [False] * len(dong)
    for i, x in enumerate(dong):
        if x["no"]:
            ung = cho.get((x["gs"], x["tk"], x["du"], x["no"]))
            if ung:
                dung[ung.pop()] = True
                dung[i] = True
        elif not x["co"]:
            dung[i] = True
    nhom = defaultdict(lambda: [0, 0, []])
    for i, x in enumerate(dong):
        if not dung[i]:
            a, b = (x["tk"], x["du"]) if x["no"] else (x["du"], x["tk"])
            g = nhom[(x["gs"], a, b)]
            g[0] += x["no"]
            g[1] += x["co"]
            g[2].append(i)
    for no, co, ids in nhom.values():
        if abs(no - co) <= 1:
            for i in ids:
                dung[i] = True
    return [x for i, x in enumerate(dong) if not dung[i]]


def doi_chieu_so_cai(dong, so_cai):
    """Mỗi tài khoản trên sổ cái: tổng NKC của tài khoản và tài khoản con so với cộng số phát sinh."""
    out = []
    for tk in sorted(so_cai):
        cs = so_cai[tk]["cs"]
        if not cs:
            continue
        no = sum(x["no"] for x in dong if x["tk"].startswith(tk))
        co = sum(x["co"] for x in dong if x["tk"].startswith(tk))
        out.append((tk, no, round(cs[0]), no - round(cs[0]), co, round(cs[1]), co - round(cs[1])))
    thieu = sorted({x["tk"] for x in dong if not any(x["tk"].startswith(t) for t in so_cai)})
    return out, thieu


def bang(ws, tieu_de, rong, dong, tien=()):
    ws.append(tieu_de)
    for c in ws[ws.max_row]:
        c.font = Font(name="Times New Roman", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in dong:
        ws.append(list(r))
        for j, c in enumerate(ws[ws.max_row], 1):
            c.font = Font(name="Times New Roman", size=10)
            if j in tien:
                c.number_format = "#,##0"
            if hasattr(c.value, "year"):
                c.number_format = "dd/mm/yyyy"
    for i, w in enumerate(rong):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    ws.freeze_panes = "A2"


def main(cfg_path):
    cfg_path = Path(cfg_path).resolve()
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    goc = Path(cfg["thu_muc_ho_so"])
    kq = Path(cfg.get("thu_muc_ket_qua", "."))
    kq = kq if kq.is_absolute() else (cfg_path.parent / kq).resolve()
    ky = [int(y) for y in cfg["ky"]]
    tom, le, cai, tu = [], [], [], []
    for y in ky:
        mau = cfg["nguon"]["nkc"]  # một mẫu có {nam}, hoặc {năm: mẫu} khi tên tệp mỗi năm một kiểu
        mau = mau.get(str(y), "") if isinstance(mau, dict) else mau.replace("{nam}", str(y))
        p = tv.tim(goc, mau) if mau else None
        if not p:
            tom.append((y, "Không có sổ nhật ký chung", None, None))
            continue
        d = doc_nkc(p)
        no, co = sum(x["no"] for x in d), sum(x["co"] for x in d)
        theo_ct = defaultdict(int)
        for x in d:
            theo_ct[(x["gs"], x["ct"])] += x["no"] - x["co"]
        lech_ct = sum(1 for v in theo_ct.values() if abs(v) > 1)
        con = can_theo_cap(d)
        tom += [(y, "Dòng bút toán", len(d), p.name), (y, "Tổng phát sinh Nợ", no, None), (y, "Tổng phát sinh Có", co, None),
                (y, "Chênh Nợ trừ Có toàn sổ", no - co, "Phải bằng 0"), (y, "Chứng từ không tự cân (xét riêng từng số)", lech_ct, "Cách cũ"),
                (y, "Dòng không có dòng đối ứng sau khi ghép chéo", len(con), "Cần xem" if con else "Đã đối ứng hết"),
                (y, "Số tiền các dòng đó", sum(x["no"] + x["co"] for x in con), None)]
        le += [(y, x["gs"], x["ct"], x["dg"], x["tk"], x["du"], x["no"], x["co"], x["dong"]) for x in con]
        tu += [(y, x["gs"], x["ct"], x["dg"], x["tk"], x["du"], x["no"], x["co"], x["dong"]) for x in d if x["tk"] == x["du"]]
        mau = cfg["nguon"].get("so_cai", "")
        m = mau.get(str(y), "") if isinstance(mau, dict) else mau
        ps = tv.tim(goc, m.replace("{nam}", str(y))) if m else None
        if not ps:
            tom.append((y, "Đối chiếu sổ cái", None, "Không có sổ cái (sổ chi tiết tài khoản đối khớp ở bước kiểm đọc)"))
            continue
        rows, thieu = doi_chieu_so_cai(d, tv.doc_so_cai(ps))
        lech = [r for r in rows if r[3] or r[6]]
        tom += [(y, "Tài khoản đối chiếu với sổ cái", len(rows), ps.name), (y, "Tài khoản lệch", len(lech), ", ".join(r[0] for r in lech) or "Khớp"),
                (y, "Tài khoản có trên NKC, không có trên sổ cái", len(thieu), ", ".join(thieu) or None)]
        cai += [(y,) + r for r in rows]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Kiem_tra"
    bang(ws, ["Năm", "Hạng mục", "Giá trị", "Ghi chú"], (8, 52, 22, 70), tom, tien=(3,))
    bang(wb.create_sheet("Khong_doi_ung"), ["Năm", "Ngày ghi sổ", "Số CT", "Diễn giải", "TK", "TK đối ứng", "PS Nợ", "PS Có", "Dòng gốc"],
         (8, 14, 14, 70, 10, 12, 18, 18, 10), le, tien=(7, 8))
    bang(wb.create_sheet("Doi_chieu_So_Cai"), ["Năm", "TK", "NKC Nợ", "Sổ cái Nợ", "Chênh Nợ", "NKC Có", "Sổ cái Có", "Chênh Có"],
         (8, 10, 20, 20, 16, 20, 20, 16), cai, tien=(3, 4, 5, 6, 7, 8))
    bang(wb.create_sheet("Tu_doi_ung"), ["Năm", "Ngày ghi sổ", "Số CT", "Diễn giải", "TK", "TK đối ứng", "PS Nợ", "PS Có", "Dòng gốc"],
         (8, 14, 14, 70, 10, 12, 18, 18, 10), tu, tien=(7, 8))
    out = kq / f"NKC_Doi_chieu_{cfg['mst']}_{ky[0]}-{ky[-1]}.xlsx"
    wb.save(out)
    for r in tom:
        print(r[0], "|", r[1], "|", r[2], "|", r[3] if r[3] else "")
    print("tự đối ứng:", len(tu), "| ghi:", out)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    main(sys.argv[1])
