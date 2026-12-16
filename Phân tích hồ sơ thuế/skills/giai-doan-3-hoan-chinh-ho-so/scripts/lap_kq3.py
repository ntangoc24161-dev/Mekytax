"""Lệnh 3 (phần KQ3 nội bộ): KQ3 kết luận (80 quy tắc, 28 tiêu chí), danh sách dấu hiệu, tệp giải trình 10 sheet.

    python lap_kq3.py <cau_hinh_ho_so.json> --ver v1

Không ghi đè. Dấu hiệu là nội dung cần giải trình, không phải kết luận vi phạm. Tệp giải trình có thông tin cảnh báo: không gửi ra ngoài nguyên trạng.

Chat "chạy lệnh 3" còn phải chạy tiếp bản gửi công ty (cùng lệnh, script khác, không gọi từ đây):
    python skills/phan-tich-ho-so-thue/scripts/bo_dung/chay.py <cau_hinh_ho_so.json> --thu <thư mục thử>
    python skills/phan-tich-ho-so-thue/scripts/bo_dung/chay.py <cau_hinh_ho_so.json>
    python skills/phan-tich-ho-so-thue/scripts/kiem_ban_gui.py <KQ3_Gui_NNT_Giai_trinh_*.xlsx>
Không gọi chay_ho_so.py khi chỉ chạy Lệnh 3.
"""
import argparse
import collections
import datetime as dt
import json
import shutil
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string
from openpyxl.utils import get_column_letter as L_

sys.dont_write_bytecode = True
SK = Path(__file__).resolve().parents[2]
for _p in ("giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts", "phan-tich-xnt-kho/scripts"):
    sys.path.insert(0, str(SK / _p))
from kq2_chung import MAU, DuLieu, so, tv  # noqa: E402
import quy_tac as Q  # noqa: E402

BO = MAU / "Bo_bieu_mau_chuan_phan_tich_ho_so_thue.xlsx"
LV = {"Cao": 3, "Trung bình": 2, "Thấp": 1, "Thông tin": 0}
CANH = Side(style="thin", color="D9D9D9")
KE = Border(left=CANH, right=CANH, top=CANH, bottom=CANH)
vn = Q.vn


def font(bold=False, color="000000", size=10, i=False):
    return Font(name="Times New Roman", size=size, bold=bold, color=color, italic=i)


def catalog(d):
    wb = openpyxl.load_workbook(BO, read_only=True, data_only=True)
    rules = {}
    for r in wb["04_Quy_tac_rui_ro"].iter_rows(values_only=True):
        if r and r[0] and len(str(r[0])) == 4 and str(r[0])[:2].isalpha() and str(r[0])[2:].isdigit():
            rules[r[0]] = dict(name=r[2], level=r[7], check=r[8])
    tcs = []
    for r in wb["08_Master_28TC"].iter_rows(values_only=True):
        if r and str(r[0] or "").startswith("TC") and str(r[0])[2:].isdigit() and int(str(r[0])[2:]) <= 28:
            tcs.append(dict(id=f"TC{int(str(r[0])[2:]):02d}", name=r[1], cls=r[2], thr=r[3], sug=r[6],
                            rules=[x for x in r[7:10] if x and len(str(x)) == 4 and str(x)[:2].isalpha()]))
    ps = Q.tham_so(wb)
    kha = openpyxl.load_workbook(d.h.tep_kq("kq1_3"), read_only=True, data_only=True)["KQ1_Kha_nang_phan_tich"]
    tep, thu_tu = {}, []
    for r in kha.iter_rows(values_only=True):
        if r and r[0] in rules:
            tep[r[0]] = r[5]
            thu_tu.append(r[0])
    if not (len(thu_tu) == len(rules) == 80 and len(tcs) == 28):
        raise SystemExit(f"Danh mục không đủ: {len(thu_tu)} quy tắc, {len(tcs)} tiêu chí")
    return rules, tcs, tep, thu_tu, ps


def diem(r, rule):
    if r["result"] != "Có phát hiện":
        return None, None, None
    level = r.get("level") or rule["level"]
    v = abs(r.get("V") or 0)
    s = 3 if v >= 100_000_000 else 2 if v >= 10_000_000 else 1
    return level, s, LV[level] * s


def o_dau(ws, ref, val):
    """Ghi giá trị vào ô ngay sau vùng nhãn `ref` ở đầu trang."""
    row, cot = int("".join(c for c in ref if c.isdigit())), column_index_from_string("".join(c for c in ref if c.isalpha()))
    cuoi = next((m.max_col for m in ws.merged_cells.ranges if m.min_row <= row <= m.max_row and m.min_col <= cot <= m.max_col), cot)
    c = ws.cell(row, cuoi + 1)
    if type(c).__name__ == "MergedCell":
        m = next(m for m in ws.merged_cells.ranges if c.coordinate in m)
        c = ws.cell(m.min_row, m.min_col)
    c.value, c.font = val, font(True)


def kq3_chinh(d, R, rules, tcs, tep, thu_tu, dich, ver, muc, can_cu):
    shutil.copy2(MAU / "KQ3_Ket_luan_danh_gia.xlsx", dich)
    wb = openpyxl.load_workbook(dich)
    ws = wb["KQ3"]
    ky = f"{d.ky[0]}-{d.ky[-1]}"
    tc_of = collections.defaultdict(list)
    for t in tcs:
        for c in t["rules"]:
            tc_of[c].append(t["id"])
    cs, cl, rows = collections.Counter(), collections.Counter(), []
    for i, code in enumerate(thu_tu):
        rule, r = rules[code], R[code]
        level, s, point = diem(r, rule)
        cs[r["status"]] += 1
        if level:
            cl[level] += 1
        found = r["result"] == "Có phát hiện"
        cao = found and level in ("Cao", "Trung bình")
        vals = {"A": f"{code}|{d.h.mst}|{ky}", "B": tep.get(code) or "Trực tiếp", "C": code[:2], "D": code, "E": rule["name"], "F": ", ".join(tc_of.get(code, [])) or None,
                "G": r.get("obj") or ("NNT" if found else None), "H": ky, "I": r.get("A"), "J": r.get("Av"), "K": r.get("B"), "L": r.get("Bv"), "M": r.get("M"),
                "N": r.get("thr"), "O": r["status"], "P": r["result"], "Q": r.get("label") if found else None, "R": level, "S": s, "T": point, "U": r.get("tax"),
                "V": round(r["V"]) if found and r.get("V") is not None else None, "Y": r.get("src"), "AA": r.get("missing"), "AB": rule["check"] if cao else None,
                "AC": r.get("docs") if found else None, "AF": r.get("note"), "AH": r.get("q") if cao else None}
        rows.append(dict(r, code=code, name=rule["name"], level=level, point=point, check=rule["check"]))
        for col, v in vals.items():
            c = ws[f"{col}{10 + i}"]
            c.value, c.font, c.border = v, font(), KE
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if col in "JLMV" and isinstance(v, (int, float)):
                c.number_format = "#,##0" if float(v).is_integer() or abs(v) > 100 else "0.0000"
        if level in ("Cao", "Trung bình"):
            for col in "PR":
                ws[f"{col}{10 + i}"].fill = PatternFill("solid", fgColor="FCE4D6" if level == "Cao" else "FFF2CC")
                ws[f"{col}{10 + i}"].font = font(level == "Cao", "C00000" if level == "Cao" else "B25900")
    for ref, val in {"A2": d.h.mst, "F2": d.h.ten, "A3": ky, "F3": muc, "A4": ver, "F4": "1.4", "A5": dt.date.today().strftime("%d/%m/%Y"), "F5": can_cu,
                     "A6": " | ".join(f"{k} {v}" for k, v in cs.items()), "F6": " | ".join(f"{k} {cl[k]}" for k in LV),
                     "A7": "Chưa tính cột W: chờ giải trình và cán bộ quyết định", "F7": "Dữ liệu công ty: Một phần. Tổng đề xuất truy thu: chưa có (cán bộ nhập)"}.items():
        o_dau(ws, ref, val)
    for col, w in dict(A=26, B=12, C=7, D=8, E=40, F=10, G=26, H=11, I=32, J=34, K=24, L=28, M=28, N=18, O=22, P=16, Q=9, R=11, S=9, T=7, U=8, V=17, W=14, X=12,
                       Y=32, Z=18, AA=34, AB=40, AC=34, AD=14, AE=14, AF=40, AG=14, AH=40, AI=14, AJ=24, AK=18, AL=16, AM=14).items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "F10"
    ws.auto_filter.ref = "A9:AM89"

    w2 = wb["Danh_gia_28_tieu_chi_rui_ro"]
    if w2.max_row >= 4:
        w2.delete_rows(4, w2.max_row - 3)
    tong = collections.Counter()
    for i, tc in enumerate(tcs):
        parts, levels, chay = [], [], False
        for code in tc["rules"]:
            x = R[code]
            lv = diem(x, rules[code])[0]
            if x["status"] == Q.RUN:
                chay = True
                v = x.get("Av")
                parts.append(f"{code} {x['result']} ({x.get('A', '')}: {vn(v) if isinstance(v, (int, float)) and abs(v) >= 1000 else v})")
                if lv:
                    levels.append(lv)
            else:
                parts.append(f"{code} {x['status']}: {x.get('missing', '')}")
        level = max(levels, key=LV.get) if levels else ("Không phát hiện" if chay else "Chưa đánh giá")
        tong[level] += 1
        for c_, v in enumerate([tc["id"], tc["name"], tc["cls"], tc["thr"], "; ".join(parts)[:900] or "Không gắn quy tắc máy", level, tc["sug"] if levels else None], 1):
            c = w2.cell(4 + i, c_, v)
            c.font, c.border, c.alignment = font(), KE, Alignment(wrap_text=True, vertical="top")
        if level in ("Cao", "Trung bình"):
            w2.cell(4 + i, 6).fill = PatternFill("solid", fgColor="FCE4D6" if level == "Cao" else "FFF2CC")
    for col, w in zip("ABCDEFG", (8, 52, 18, 24, 90, 16, 48)):
        w2.column_dimensions[col].width = w
    wb.save(dich)
    return rows, cs, cl, tong


def bang(ws, r, tieu_de, cot, dong, tien=(), pt=(), rong=None):
    """Một phần trong sheet: tiêu đề, dòng cột, dữ liệu. Trả dòng kế tiếp."""
    ws.cell(r, 1, tieu_de).font = font(True, "1F4E78", 11)
    for c, h in enumerate(cot, 1):
        x = ws.cell(r + 1, c, h)
        x.font, x.border, x.fill = font(True, "FFFFFF"), KE, PatternFill("solid", fgColor="1F4E78")
        x.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    for i, line in enumerate(dong or [["Không phát sinh"]], r + 2):
        for c, v in enumerate(line, 1):
            x = ws.cell(i, c, v)
            x.font, x.border = font(), KE
            x.alignment = Alignment(wrap_text=isinstance(v, str), vertical="top")
            if isinstance(v, dt.date):
                x.number_format = "dd/mm/yyyy"
            elif isinstance(v, (int, float)) and c in pt:
                x.number_format = "0.00%"
            elif isinstance(v, (int, float)) and c in tien:
                x.number_format = "#,##0"
    return r + 2 + max(len(dong), 1) + 1


def dau_sheet(ws, text, ghi_chu, rong):
    ws["A1"].value, ws["A1"].font = text, font(True, "1F4E78", 13)
    ws["A2"].value, ws["A2"].font = ghi_chu, font(i=True)
    for c, w in enumerate(rong, 1):
        ws.column_dimensions[L_(c)].width = w
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def chinh_qtt(goc):
    """{chỉ tiêu: text} của phần CTieuTKhaiChinh trong tờ khai XML."""
    return {x.tag.split("}")[-1]: x.text for x in next(e for e in goc.iter() if e.tag.split("}")[-1] == "CTieuTKhaiChinh").iter()}


def tncn_bo_sung(to_khai_nam, ys):
    """Quyết toán TNCN (mã 953) bản nộp sau cùng là bản bổ sung (số lần > 0) và còn thuế phải nộp [40]:
    [(năm, số lần, lao động [16], thu nhập chịu thuế [23], thuế phải khấu trừ [38], thuế còn phải nộp [40])]."""
    ra = []
    for y in ys:
        k = to_khai_nam.get(("953", y))
        if not k or not k[0]:
            continue
        m = chinh_qtt(k[1])
        if so(m.get("ct40")) > 0:
            ra.append((y, k[0], so(m.get("ct16")), so(m.get("ct23")), so(m.get("ct38")), so(m.get("ct40"))))
    return ra


def ngoai_quy_tac(d, o):
    """Dấu hiệu rút từ sổ nhưng không thuộc 80 quy tắc: [(dấu hiệu, số liệu, số tiền, chứng từ, câu hỏi)]."""
    ra = []
    ys_bc = [y for y in d.ky if y in d.bctc]
    ys = [y for y in d.ky if y in d.nam_nkc]  # dấu hiệu rút từ sổ: chỉ năm có sổ nhật ký chung
    L = o["L"]
    luong = {y: sum(l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("334")) for y in ys}
    qtt = {}
    for y in ys:
        k = d.to_khai_nam.get(("953", y))
        if k:
            m = {e.tag.split("}")[-1]: e.text for e in next(e for e in k[1].iter() if e.tag.split("}")[-1] == "CTieuTKhaiChinh").iter()}
            qtt[y] = so(m.get("ct23"))
    lech_luong = {y: round(luong[y] - v) for y, v in qtt.items() if luong[y] and abs(luong[y] - v) > 50_000_000}
    if lech_luong:
        ra.append(("Tiền lương trên sổ cao hơn thu nhập chịu thuế trên quyết toán TNCN", "; ".join(f"{y}: sổ {vn(luong[y])}, quyết toán {vn(qtt[y])}" for y in lech_luong),
                   sum(v for v in lech_luong.values() if v > 0), "Bảng lương, hợp đồng lao động, chứng từ chi, danh sách BHXH, bảng đối chiếu lương",
                   "Giải trình chênh lệch giữa tiền lương hạch toán và thu nhập kê khai trên quyết toán thuế TNCN."))
    if o["gop"]:
        ra.append(("Giá vốn thành phẩm kết chuyển một bút toán cuối năm", "; ".join(f"{y}: {vn(v)}" for y, v in sorted(o["gop"].items())), sum(o["gop"].values()),
                   "Bảng tính giá thành, định mức, phiếu xuất kho theo từng lần bán", "Cung cấp bảng tính giá thành và chi tiết giá vốn theo từng hóa đơn bán."))
    ghi154 = {y: sum(l["no"] for l in d.nkc if l["y"] == y and l["tk"].startswith("154") and l["du"].startswith("331")) for y in ys}
    tong154 = {y: sum(l["no"] for l in d.nkc if l["y"] == y and l["tk"].startswith("154") and l["no"]) for y in ys}
    nang = [y for y in ys if tong154[y] and ghi154[y] / tong154[y] > 0.5]
    if nang:
        ra.append(("Chi phí sản xuất ghi thẳng TK 154 từ phải trả người bán, không qua kho", "; ".join(f"{y}: {vn(ghi154[y])}" for y in nang), sum(ghi154[y] for y in nang),
                   "Phiếu giao nhận, phiếu cân, định mức tiêu hao, hợp đồng mua, bảng tính giá thành", "Giải trình nguyên vật liệu mua không nhập kho: giao nhận, tiêu hao, kiểm soát số lượng."))
    gv_bc = {y: round(sum(l["no"] for l in d.nkc if l["y"] == y and l["tk"].startswith("632") and not l["du"].startswith("911")) - o["L"][y]["11"]) for y in ys if y in o["L"]}
    gv_lech = {y: v for y, v in gv_bc.items() if abs(v) > 1_000_000}
    if gv_lech and o["theo_hd"]:
        ra.append(("Giá vốn trên sổ khác BCTC", "; ".join(f"{y}: {vn(v)}" for y, v in gv_lech.items()), sum(abs(v) for v in gv_lech.values()),
                   "BCTC, sổ cái TK 632, bút toán điều chỉnh sau khi nộp", "Giải trình chênh lệch giá vốn giữa sổ kế toán và BCTC đã nộp."))
    if ys and not any(luong.values()):
        ra.append(("Gần như không có lao động, tiền lương so với quy mô doanh thu",
                   "Doanh thu " + "; ".join(f"{y}: {vn(L[y]['01'])}" for y in ys if y in L) + "; sổ không phát sinh TK 334", None,
                   "Danh sách BHXH, hợp đồng lao động hoặc thuê ngoài, tờ khai TNCN quý", "Ai thực hiện mua bán, giao nhận, giữ kho, kế toán; chi phí được hạch toán ở đâu?"))
    ys = ys_bc  # phần dưới chỉ dùng BCTC và tờ khai
    bs = tncn_bo_sung(d.to_khai_nam, ys)
    if bs:
        ra.append(("Quyết toán TNCN khai bổ sung phát sinh thuế còn phải nộp",
                   "; ".join(f"{y}: bổ sung lần {lan}, {vn(ld)} lao động, thu nhập chịu thuế {vn(tn)}, thuế còn phải nộp [40] {vn(con)}" for y, lan, ld, tn, _, con in bs),
                   sum(x[5] for x in bs), "Giấy nộp tiền số thuế khai bổ sung và tiền chậm nộp, bảng lương, hợp đồng lao động, danh sách lao động từng năm",
                   "Đã nộp số thuế khai bổ sung và tiền chậm nộp chưa, ngày nộp? Vì sao quyết toán lần đầu kê khai ít lao động và thu nhập hơn?"))
    ton = {y: o["B"][y]["110"] for y in ys}
    vay = {y: o["B"][y]["316"] for y in ys}
    quy = collections.defaultdict(float)
    sc = {}
    for y in ys:
        p = d.h.tep("bctc", y)
        from xml.etree import ElementTree as ET
        for e in ET.parse(p).getroot().iter():
            if e.tag.split("}")[-1] == "SoDuCuoiKy":
                sc[y] = next((so(x.text) for x in e.iter() if x.tag.split("}")[-1] == "ct111"), None)
    if any((sc.get(y) or 0) > 1_000_000_000 and vay[y] for y in ys):
        ra.append(("Tồn quỹ tiền mặt rất lớn trong khi đang vay", "Dư TK 111 cuối năm " + "; ".join(f"{y}: {vn(sc.get(y) or 0)}" for y in ys)
                   + ". Vay [316] " + "; ".join(f"{y}: {vn(vay[y])}" for y in ys) + ". Chi phí tài chính [22] " + "; ".join(f"{y}: {vn(L[y]['22'])}" for y in ys),
                   sc.get(ys[-1]), "Biên bản kiểm quỹ, sổ quỹ, hợp đồng vay, sao kê", "Vì sao tồn quỹ lớn mà vẫn vay; kiểm kê quỹ cuối năm?"))
    if o["som"]:
        ra.append(("Doanh thu ghi sổ trước ngày lập hóa đơn", "; ".join(f"số {s['ct']}: ghi {s['ngay']:%d/%m/%Y}, hóa đơn {x['ngay']:%d/%m/%Y}" for s, x in o["som"]),
                   sum(s["dt"] for s, _ in o["som"]), "Phiếu xuất kho, biên bản giao hàng", "Giải trình thời điểm giao hàng và thời điểm lập hóa đơn."))
    return ra


def dau_hieu(d, o, rows, them, dich):
    thay = sorted([r for r in rows if r["result"] == "Có phát hiện" and r["level"] != "Thông tin"], key=lambda r: (-r["point"], -abs(r.get("V") or 0)))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh_gia_Dau_hieu_Bat_thuong"
    head = f"{d.h.ten} - MST {d.h.mst} - kỳ {d.ky[0]}-{d.ky[-1]}"
    dau_sheet(ws, f"DẤU HIỆU BẤT THƯỜNG - {head}", "Sắp theo điểm. Là dấu hiệu cần giải trình, chưa phải kết luận vi phạm. Số tiền là cơ sở tính, không phải số thuế truy thu; không cộng các dòng với nhau.",
              (6, 46, 56, 12, 9, 7, 18, 42, 40, 10, 40))
    data = []
    for i, r in enumerate(thay, 1):
        v = r.get("Av")
        key = f"{r.get('A', '')}: {vn(v) if isinstance(v, (int, float)) else v}"
        if r.get("B"):
            b = r.get("Bv")
            key += f"; {r['B']}: {vn(b) if isinstance(b, (int, float)) else b}"
        data.append([i, r["name"], key[:700], r["level"], r.get("label"), r["point"], round(r["V"]) if r.get("V") is not None else None, r["check"], r.get("docs"), r["code"], r.get("note")])
    nxt = bang(ws, 4, "A. Theo 80 quy tắc", ["STT", "Dấu hiệu", "Số liệu then chốt", "Mức", "Nhãn", "Điểm", "Số tiền liên quan", "Hướng kiểm tra", "Chứng từ cần xem", "Mã quy tắc", "Lưu ý"], data, tien=(7,))
    bang(ws, nxt, "B. Ngoài 80 quy tắc (rút từ sổ, chưa chấm điểm)", ["STT", "Dấu hiệu", "Số liệu then chốt", "", "", "", "Số tiền liên quan", "Câu hỏi", "Chứng từ cần xem"],
         [[i, a, b, None, None, None, round(c) if c else None, q, doc] for i, (a, b, c, doc, q) in enumerate(them, 1)], tien=(7,))
    ws.freeze_panes = "C5"
    wb.save(dich)
    return thay


def giai_trinh(d, o, thay, them, dich):
    ten = ["00_Tong_hop_chi_tiet", "1_NCC_F0_CanhBao", "2_NCC_DKKD_bat_thuong", "3_Ty_le_gia_von", "4_HD_ban_duoi_gia", "5_Khong_vay_no_EBITDA", "6_Top5_NCC",
           "7_Lech_HDDT_BangKe", "8_Cong_no_TK131_TK331", "9_TNCN_NLD"]
    wb = openpyxl.Workbook()
    S = {}
    for i, n in enumerate(ten):
        S[n] = wb.active if not i else wb.create_sheet(n)
        S[n].title = n
    ys, L, B = d.ky, o["L"], o["B"]
    head = f"{d.h.ten} - MST {d.h.mst} - kỳ {ys[0]}-{ys[-1]}"
    GT = "Giải trình của NNT"

    ws = S[ten[0]]
    dau_sheet(ws, f"TỔNG HỢP NỘI DUNG ĐỀ NGHỊ GIẢI TRÌNH - {head}", "Người nộp thuế điền cột Giải trình và gửi kèm chứng từ. Tệp có thông tin cảnh báo: không gửi ra ngoài nguyên trạng.", (6, 12, 76, 18, 52, 44))
    asks = [(r["code"], r["q"], r.get("V"), r.get("docs")) for r in thay if r.get("q")] + [("Ngoài QT", q, c, doc) for a, b, c, doc, q in them]
    bang(ws, 4, "Danh mục", ["STT", "Mã quy tắc", "Nội dung đề nghị giải trình", "Số tiền liên quan", "Chứng từ đề nghị cung cấp", GT],
         [[i, a, b, round(c) if c else None, e, None] for i, (a, b, c, e) in enumerate(asks, 1)], tien=(4,))

    ws = S[ten[1]]
    dau_sheet(ws, f"NGƯỜI BÁN THUỘC SHEET F0 - {head}", "Người bán chỉ so sheet F0 của sổ cảnh báo (N03). Không thấy trong sổ chưa phải xác nhận an toàn.", (18, 70, 50, 20, 34))
    bang(ws, 4, "Danh sách", ["MST", "Tên người bán", "Công văn", "Giá trị mua", GT], [[s["mst"], s["ten"], "; ".join(s["cv"]), round(s["gt"]), None] for s in o["mua_f0"]], tien=(4,))

    ws = S[ten[2]]
    dau_sheet(ws, f"NGƯỜI BÁN TRẠNG THÁI KHÁC ĐANG HOẠT ĐỘNG - {head}", "Danh bạ ghi trạng thái lúc tải, không phải lịch sử tại ngày lập hóa đơn.", (18, 56, 52, 16, 18, 15, 14, 34))
    bt = [s for s in o["ncc"] if Q.la_bat_thuong(s["tt"])]
    bang(ws, 4, "Danh sách", ["MST", "Tên người bán", "Trạng thái", "Ngày đổi trạng thái", "Giá trị mua", "Thuế GTGT", "Số HĐ lập từ ngày đó", GT],
         [[s["mst"], s["ten"], s["tt"], s["ngay_doi"], round(s["gt"]), round(s["thue"]), len(s["sau"]), None] for s in bt], tien=(5, 6, 7))

    ws = S[ten[3]]
    dau_sheet(ws, f"DOANH THU, GIÁ VỐN - {head}", "BCTC là bản nộp cơ quan thuế. Công ty chưa cung cấp sổ chi tiết mua hàng.", (34, 20, 20, 18, 52, 20, 34))
    data = [[str(y), round(sum(s["dt"] for s in o["ct"] if s["y"] == y)), round(sum(s["gv"] for s in o["ct"] if s["y"] == y)),
             L[y]["01"] if y in L else None, L[y]["11"] if y in L else None, L[y]["20"] if y in L else None,
             (L[y]["11"] / L[y]["10"] if L[y]["10"] else None) if y in L else None] for y in ys]
    nxt = bang(ws, 4, "Theo năm", ["Năm", "Doanh thu sổ 511", "Giá vốn sổ 632", "BCTC [01]", "BCTC [11]", "BCTC [20]", "Giá vốn / DT"], data, tien=(2, 3, 4, 5, 6), pt=(7,))
    mh = collections.defaultdict(lambda: [0.0, 0.0])
    for l in [] if o["theo_hd"] else d.nkc:  # diễn giải ghi tên khách thì không lập bảng theo mặt hàng
        if l["tk"].startswith(("511", "632")) and not l["du"].startswith("911"):
            k = (l["y"], " ".join((l["dg"] or "").split(" - ", 1)[-1].split()).lower())
            mh[k][0 if l["tk"].startswith("511") else 1] += (l["co"] - l["no"]) if l["tk"].startswith("511") else (l["no"] - l["co"])
    bang(ws, nxt, "Mặt hàng có giá vốn không thấp hơn doanh thu", ["Năm", "Mặt hàng", "Doanh thu", "Giá vốn", GT],
         [[str(y), t, round(a), round(b), None] for (y, t), (a, b) in sorted(mh.items(), key=lambda x: x[1][0] - x[1][1]) if b >= a], tien=(3, 4))

    ws = S[ten[4]]
    dau_sheet(ws, f"CHỨNG TỪ BÁN KHÔNG CÓ LÃI GỘP - {head}", "Doanh thu và giá vốn cùng ngày, cùng số chứng từ trên nhật ký chung.", (8, 12, 14, 50, 18, 18, 18, 34))
    bang(ws, 4, "Danh sách", ["Năm", "Chứng từ", "Ngày", "Mặt hàng", "Doanh thu", "Giá vốn", "Lãi gộp", GT],
         [[str(s["y"]), s["ct"], s["ngay"], "; ".join(s["mh"])[:120], round(s["dt"]), round(s["gv"]), round(s["dt"] - s["gv"]), None] for s in o["lo"]], tien=(5, 6, 7))

    ws = S[ten[5]]
    dau_sheet(ws, f"VAY NỢ, LÃI VAY, TIỀN MẶT - {head}", "Công ty CÓ vay. Chưa xét khống chế lãi vay vì chưa có phụ lục giao dịch liên kết.", (40, 22, 22, 44))
    nxt = bang(ws, 4, "Chỉ tiêu BCTC", ["Chỉ tiêu"] + [str(y) for y in ys] + [GT],
               [[n] + [kho[y][c] if y in kho else None for y in ys] + [None] for n, kho, c in (("Tiền [110]", B, "110"), ("Vay và nợ thuê tài chính [316]", B, "316"), ("Chi phí tài chính [22]", L, "22"),
                                                                        ("Trong đó lãi vay [23]", L, "23"), ("Lợi nhuận trước thuế [50]", L, "50"))], tien=tuple(range(2, 2 + len(ys))))
    bang(ws, nxt, "Phiếu chi tiền mặt đạt ngưỡng", ["Số phiếu và ngày", "Số tiền", "TK đối ứng", "Nội dung / giải trình"],
         [[f"{p['ct']} - {p['ngay']:%d/%m/%Y}", round(p["tong"]), ", ".join(p["du"]), p["nd"]] for p in o["chi_lon"]], tien=(2,))

    ws = S[ten[6]]
    dau_sheet(ws, f"5 NGƯỜI BÁN LỚN NHẤT - {head}", "Cơ sở: HĐĐT mua vào còn hiệu lực.", (7, 18, 66, 20, 11, 34))
    bang(ws, 4, "Danh sách", ["Hạng", "MST", "Tên", "Giá trị chưa thuế", "Tỷ trọng", GT],
         [[i, s["mst"], s["ten"], round(s["gt"]), s["gt"] / o["tong_mua"], None] for i, s in enumerate(o["ncc"][:5], 1)], tien=(4,), pt=(5,))

    ws = S[ten[7]]
    dau_sheet(ws, f"CHÊNH LỆCH TỜ KHAI, HĐĐT, BẢNG KÊ - {head}", "Ghép theo số hóa đơn và MST, sau đó theo ngày và số tiền.", (14, 18, 50, 18, 18, 18, 18, 18, 18, 18))
    data = []
    for y in ys:
        for q in range(1, 5):
            t = o["tk"].get((y, q))
            if not t:
                continue
            tong = lambda ds, c: round(sum(x["gt"] for x in ds if x["chieu"] == c and x["nam"] == y and (x["ngay"].month - 1) // 3 + 1 == q))
            a, b, c, e = tong(o["inv"], "BAN"), tong(o["bk"], "BAN"), tong(o["inv"], "MUA"), tong(o["bk"], "MUA")
            data.append([f"Q{q}/{y}", so(t["ct34"]), a, b, a - so(t["ct34"]), so(t["ct23"]), c, e, c - so(t["ct23"]), e - so(t["ct23"])])
    nxt = bang(ws, 4, "Theo quý", ["Quý", "TK [34]", "HĐĐT bán", "Bảng kê bán", "HĐĐT - [34]", "TK [23]", "HĐĐT mua", "Bảng kê mua", "HĐĐT - [23]", "BK - [23]"], data, tien=tuple(range(2, 11)))
    g = o["ghep_MUA"]
    nxt = bang(ws, nxt, "Hóa đơn mua chỉ có trên bảng kê", ["Số HĐ", "MST", "Tên", "Ngày", "Giá trị", GT], [[x["so"], x["mst"], x["ten"], x["ngay"], round(x["gt"]), None] for x in g["chi_bang_ke"]], tien=(5,))
    nxt = bang(ws, nxt, "Hóa đơn cùng số, cùng MST nhưng lệch tiền", ["Số HĐ", "MST", "Tên", "Theo HĐĐT", "Theo bảng kê", "Chênh"],
               [[b["so"], b["mst"], b["ten"], round(a["gt"]), round(b["gt"]), round(a["gt"] - b["gt"])] for b, a in g["lech_tien"]], tien=(4, 5, 6))
    bang(ws, nxt, "Hóa đơn mua trên HĐĐT không có trên bảng kê", ["Số HĐ", "MST", "Tên", "Ngày", "Giá trị", GT],
         [[x["so"], x["mst_hien"], x["ten"], x["ngay"], round(x["gt"]), None] for x in sorted(g["chi_hddt"], key=lambda x: -x["gt"])], tien=(5,))

    ws = S[ten[8]]
    dau_sheet(ws, f"CÔNG NỢ VÀ THANH TOÁN - {head}", "Số dư gộp theo bảng tổng hợp công nợ. Cụm hóa đơn cùng ngày là danh sách phải kiểm chứng từ thanh toán.", (36, 20, 20, 52, 16, 20, 20, 30))
    data = []
    for ten_, tkh, i in (("Phải thu (dư Nợ 131)", "131", 4), ("Người mua trả trước (dư Có 131)", "131", 5), ("Trả trước người bán (dư Nợ 331)", "331", 4), ("Phải trả người bán (dư Có 331)", "331", 5)):
        data.append([ten_] + [round(sum(x["so"][i] for x in o["cn"][(tkh, y)][0])) if o["cn"][(tkh, y)] else None for y in ys])
    nxt = bang(ws, 4, "Số dư cuối năm", ["Chỉ tiêu"] + [str(y) for y in ys], data, tien=(2, 3))
    bang(ws, nxt, "Cụm hóa đơn mua cùng ngày, cùng người bán đạt ngưỡng", ["MST", "Số hóa đơn trong ngày", "Giá trị chưa thuế", "Tên người bán", "Ngày", "Thuế GTGT", "Tổng thanh toán", GT],
         [[o["ten_mst"].get(c["mst"], (c["mst"], ""))[0], c["n"], round(c["gt"]), o["ten_mst"].get(c["mst"], ("", ""))[1], c["ngay"], round(c["thue"]), round(c["gt"] + c["thue"]), None] for c in o["cum"]], tien=(3, 6, 7))

    ws = S[ten[9]]
    dau_sheet(ws, f"THUẾ TNCN, NGƯỜI LAO ĐỘNG - {head}", "Nguồn: quyết toán 05/QTT-TNCN bản nộp sau cùng.", (30, 18, 22, 22, 22, 22, 22, 30))
    data = []
    for y in ys:
        k = d.to_khai_nam.get(("953", y))
        if k:
            m = chinh_qtt(k[1])
            co334 = round(sum(l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("334"))) if y in d.nam_nkc else None
            lan = f"bổ sung lần {k[0]}" if k[0] else "lần đầu"
            data.append([f"{y} ({lan})", so(m.get("ct16")), so(m.get("ct23")), so(m.get("ct38")), so(m.get("ct40")), co334,
                         None if y in d.nam_nkc else "Không có sổ nhật ký chung"])
    nxt = bang(ws, 4, "Quyết toán theo năm", ["Năm (bản nộp)", "Số lao động [16]", "Thu nhập chịu thuế [23]", "Thuế phải khấu trừ [38]", "Thuế còn phải nộp [40]",
                                               "Phát sinh Có TK 334", GT], data, tien=(3, 4, 5, 6))
    dn = d.da_nguon
    if dn:
        nxt = bang(ws, nxt, "Đối chiếu tra cứu thu nhập nhiều nơi (chi tiết: KQ2.1, sheet KQ2_TNCN_Da_nguon)",
                   ["Năm", "Người trên bảng kê", "Thấy trong tra cứu", "Có thu nhập nơi khác", "Ủy quyền QT thay sai", "Mã của người khác",
                    "Một mã nhiều người", "Không thấy", "TNCT các dòng sai lệch"],
                   [[str(y), x["so_bang_ke"], x["so_tra_cuu"], x["nhieu_noi"], x["uq_sai"], x["sai_ten"], x["trung_ma"], x["khong_thay"], round(x["tnct_sai_lech"])]
                    for y, x in ((y, v["tom"]) for y, v in sorted(dn.items()))], tien=(9,))
        ds = [[str(y), b["ten"], b["mst"], b["ten_tc"], b["mst_tc"], round(b["tnct"]), b["noi_dung"]]
              for y, v in sorted(dn.items()) for b in v["sai_lech"] if b["loai"] in ("sai_ten", "trung_ma")]
        ds += [[str(y), x["ten"], x["mst"], "", x["mst_khac"], round(x["tnct_nnt"]), x["dau_hieu"]]
               for y, v in sorted(dn.items()) for x in v["nguoi"] if "Ủy quyền" in x["dau_hieu"]]
        nxt = bang(ws, nxt, "Người cần xác minh: mã của người khác, một mã nhiều người, ủy quyền quyết toán thay sai",
                   ["Năm", "Họ tên trên bảng kê", "MST trên bảng kê", "Họ tên theo tra cứu", "MST theo tra cứu / nơi khác", "TNCT tại công ty", "Nội dung"], ds, tien=(6,))
    chu = d.h.cfg.get("chu_so_huu")
    nxt = bang(ws, nxt, "Tài liệu đề nghị cung cấp", ["Tài liệu", "Tình trạng"],
               [["Danh sách đóng BHXH, hợp đồng lao động, bảng lương", "Chưa nhận"], ["Tờ khai 05/KK-TNCN các quý", "Chưa có tệp"],
                ["Giấy đăng ký doanh nghiệp (xác nhận chủ sở hữu" + (f" {chu}" if chu else "") + ")", "Chưa nhận"]])
    wb.save(dich)
    return len(asks)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--ver", required=True)
    a = ap.parse_args(argv)
    d = DuLieu(a.cau_hinh)
    ky = f"{d.ky[0]}-{d.ky[-1]}"
    dich = [d.h.kq / f"{n}_{d.h.mst}_{ky}_{a.ver}.xlsx" for n in ("KQ3_Ket_luan_danh_gia", "KQ3_Danh_gia_Dau_hieu_Bat_thuong", "KQ3_NNT_Giai_trinh_Chi_tiet")]
    co = [p.name for p in dich if p.exists()]
    if co:
        raise SystemExit(f"Đã có tệp, chọn --ver khác: {co}")
    d.h.tep_kq("kq2_1")
    d.h.tep_kq("kq2_2")
    rules, tcs, tep, thu_tu, ps = catalog(d)
    o = Q.thu_thap(d, ps)
    R = Q.danh_gia(d, o)
    thieu = [c for c in thu_tu if c not in R]
    if thieu or len(R) != 80:
        raise SystemExit(f"Chưa phủ đủ quy tắc: {thieu}")
    muc = ""
    for r in openpyxl.load_workbook(d.h.tep_kq("kq1_3"), read_only=True, data_only=True)["KQ1_Kiem_ke"].iter_rows(max_row=12, values_only=True):
        for i, v in enumerate(r):
            if v == "Mức hồ sơ (A–E)":
                muc = next((x for x in r[i + 1:] if x), "")
    t = d.h.cfg["tep_ket_qua"]
    can_cu = f"{t['kq1_3']}; {t['kq2_1']}; {t['kq2_2']}. Hóa đơn chỉ loại mã 4, 6; người bán chỉ so sheet F0 (N03)."
    rows, cs, cl, tc = kq3_chinh(d, R, rules, tcs, tep, thu_tu, dich[0], a.ver, muc, can_cu)
    them = ngoai_quy_tac(d, o)
    thay = dau_hieu(d, o, rows, them, dich[1])
    n_hoi = giai_trinh(d, o, thay, them, dich[2])
    cfg = json.loads(d.h.path.read_text(encoding="utf-8-sig"))
    cfg.setdefault("tep_ket_qua", {}).update(kq3=dich[0].name, kq3_dau_hieu=dich[1].name, kq3_giai_trinh=dich[2].name)
    d.h.path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("tệp:", [p.name for p in dich])
    print("mức hồ sơ:", muc, "| trạng thái:", dict(cs), "| mức:", dict(cl), "| 28 tiêu chí:", dict(tc))
    print("dấu hiệu:", len(thay), "+", len(them), "ngoài quy tắc | câu hỏi giải trình:", n_hoi)
    for r in thay:
        print(f"  {r['code']} {r['level']} {r['point']} {vn(r.get('V') or 0)} | {r['name'][:60]} | {str(r.get('Av'))[:70]}")
    for x in them:
        print("  NGOÀI:", x[0], "|", x[1][:200])
    print("ghi chú:", d.ghi_chu, "| nguồn thiếu:", d.h.thieu or "không")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
