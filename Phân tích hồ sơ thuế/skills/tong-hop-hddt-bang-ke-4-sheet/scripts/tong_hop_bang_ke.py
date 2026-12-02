"""Tổng hợp HĐĐT và bảng kê theo 3 giai đoạn cho MỘT hồ sơ (cau_hinh_ho_so.json). Chỉ đọc nguồn; không ghi đè bản cũ.

    python tong_hop_bang_ke.py <cau_hinh_ho_so.json>

GĐ1: HĐĐT + đối tác. GĐ2: bảng kê, ghi chú nguồn, chênh lệch. GĐ3: trạng thái, cơ quan thuế (danh bạ), cờ F0 cho người bán; NNT tra F0, F1, Công an (N03).
"""
import collections
import datetime as dt
import re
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
NS = "{urn:schemas-microsoft-com:office:spreadsheet}"
HOAT_DONG = "NNT đang hoạt động"


def bt6(v):
    """MST chuẩn: 9 số thêm 0; 10 giữ; 12 số thêm 0 và gạch; 13 số gạch trước 3 số cuối."""
    d = tv.mst(v)
    if len(d) in (9, 12):
        d = "0" + d
    return f"{d[:10]}-{d[10:]}" if len(d) == 13 else d


def khoa(v):
    return bt6(v).replace("-", "")


def danh_ba(h):
    """{MST: (trạng thái, cơ quan thuế)} từ danh bạ SpreadsheetML; None nếu không có tệp."""
    mau = h.nguon.get("danh_ba")
    p = tv.tim(h.goc, mau) if mau else None
    if not p:
        h.thieu.append("danh bạ trạng thái NNT")
        return None
    ra = {}
    for ws in ET.parse(p).getroot().findall(f"{NS}Worksheet"):
        cot = None
        for row in ws.iter(f"{NS}Row"):
            o, i = {}, 0
            for c in row.findall(f"{NS}Cell"):
                i = int(c.get(f"{NS}Index") or i + 1)
                du_lieu = c.find(f"{NS}Data")
                if du_lieu is not None:
                    o[i] = "".join(du_lieu.itertext()).strip()
                i += int(c.get(f"{NS}MergeAcross") or 0)
            if cot is None:
                if "Mã số thuế" in o.values():
                    cot = {v: k for k, v in o.items()}
                    if "Trạng thái ĐKT tổ chức" not in cot:
                        raise ValueError(f"{p.name}: không thấy cột trạng thái")
                continue
            m = khoa(o.get(cot["Mã số thuế"], ""))
            if m:
                tt = o.get(cot["Trạng thái ĐKT tổ chức"]) or o.get(cot.get("Trạng thái ĐKT cá nhân", 0)) or ""
                ra.setdefault(m, (tt, o.get(cot.get("Tên cơ quan thuế", 0), "")))
    return ra


def so_f0(h):
    p = Path(h.cfg.get("nguon_rui_ro", {}).get("cvcbrr", ""))
    if not p.is_file():
        h.thieu.append("sổ cảnh báo F0")
        return None, ""
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    ra = collections.defaultdict(list)
    for r in wb["F0"].iter_rows(min_row=8, values_only=True):
        for x in re.findall(r"\d{9,10}(?:\s*-?\s*\d{3})?", tv.chu(r[1])):
            ngay = tv.ngay(r[4])
            ra[khoa(x)].append(f"CV {tv.chu(r[3])} ngày {ngay:%d/%m/%Y}" if ngay else f"CV {tv.chu(r[3])}")
            ra[khoa(x)][-1] += f", {tv.chu(r[5])}"
    wb.close()
    return ra, f"{dt.date.fromtimestamp(p.stat().st_mtime):%d/%m/%Y}"


def bang(wb, ten, tieu_de, cot, dong, rong, tong=(), ghi_chu=None):
    ws = wb.create_sheet(ten)
    ws.append([tieu_de])
    ws.append([ghi_chu or ""])
    ws.append(list(cot))
    for r in dong:
        ws.append(list(r))
    cuoi = ws.max_row
    if tong and dong:
        t = ["Tổng cộng"] + [None] * (len(cot) - 1)
        for i in tong:
            t[i] = f"=SUBTOTAL(9,{L(i+1)}4:{L(i+1)}{cuoi})"
        ws.append(t)
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name="Times New Roman", size=10, bold=c.row in (1, 3) or (bool(tong) and c.row == cuoi + 1))
            if isinstance(c.value, (dt.date, dt.datetime)):
                c.number_format = "dd/mm/yyyy"
            elif isinstance(c.value, (int, float)) or (isinstance(c.value, str) and c.value.startswith("=")):
                c.number_format = "#,##0"
    for c in ws[3]:
        c.fill = PatternFill("solid", fgColor="D9E1F2")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for i, w in enumerate(rong, 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{L(len(cot))}{max(cuoi, 3)}"
    return ws


def main(argv):
    h = N.HoSo(argv[0])
    h.kiem_dung_ho_so()
    ky = f"{h.ky[0]}-{h.ky[-1]}"
    dich = h.kq / "cau-thanh" / f"Tong_hop_HDDT_BangKe_{h.mst}_{ky}.xlsx"
    if dich.exists():
        dich = dich.with_name(f"{dich.stem}_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
    hd = K1.in01(h)
    bk = K1.in02(h)
    db = danh_ba(h)
    f0, ngay_f0 = so_f0(h)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def tra(m):
        if db is None:
            return "Chưa tra (không có danh bạ)", ""
        return db.get(m.replace("-", ""), ("Không có trong danh bạ", ""))

    # GĐ1 + GĐ3: HĐĐT
    for chieu, ten, vai in (("MUA", "HDDT_Mua_vao", "người bán"), ("BAN", "HDDT_Ban_ra", "người mua")):
        dong = []
        for i, x in enumerate((x for x in hd if x["Chieu"] == chieu), 1):
            m = bt6(x["MST_DoiTac_chuan"])
            tt, cqt = tra(m)
            canh = "; ".join(f0.get(m.replace("-", ""), [])) if chieu == "MUA" and f0 is not None else ""
            dong.append((i, x["Ky_hieu_HD"], x["So_HD"], x["Ngay_HD"], m, x["Ten_NB"] if chieu == "MUA" else x["Ten_NM"], x["Mat_hang"], x["GT_chua_thue"],
                         x["Thue_GTGT"], x["Tong_TT"], x["Trang_thai_HD"], x["Tinh_vao_tong"], tt, cqt, canh))
        bang(wb, ten, f"HĐĐT {'MUA VÀO' if chieu == 'MUA' else 'BÁN RA'} - {h.ten} - MST {h.mst} - kỳ {ky}",
             ("STT", "Ký hiệu HĐ", "Số hóa đơn", "Ngày lập", f"MST {vai} (chuẩn)", f"Tên {vai}", "Mặt hàng", "Tiền chưa thuế", "Tiền thuế", "Tổng thanh toán",
              "Tình trạng HĐ", "Tính vào tổng", "Tình trạng hoạt động", "Cơ quan thuế quản lý", "Cảnh báo rủi ro (F0)"),
             dong, (6, 12, 12, 12, 17, 46, 30, 16, 14, 16, 12, 14, 28, 30, 40), (7, 8, 9),
             "Dòng tổng chỉ cộng hóa đơn có 'Tính vào tổng' = Có (không gồm hóa đơn đã thay thế, hủy).")
        cuoi = wb[ten].max_row
        for cot in "HIJ":
            wb[ten][f"{cot}{cuoi}"] = f'=SUMIFS({cot}4:{cot}{cuoi-1},L4:L{cuoi-1},"Có")'

    # GĐ2: bảng kê
    for chieu, ten, vai in (("MUA", "Bang_ke_Mua_vao", "người bán"), ("BAN", "Bang_ke_Ban_ra", "người mua")):
        dong = [(i, x["So_HD"], x["Ngay_HD"], bt6(x["MST_chuan"]), x["Ten_DoiTac"], x["Mat_hang"], x["GT_chua_thue"], x["Thue_GTGT"], x["Tong_tien"], *tra(bt6(x["MST_chuan"])))
                for i, x in enumerate((x for x in bk if x["Chieu"] == chieu), 1)]
        bang(wb, ten, f"BẢNG KÊ {'MUA VÀO' if chieu == 'MUA' else 'BÁN RA'} (công ty cung cấp) - MST {h.mst} - kỳ {ky}",
             ("STT", "Số hóa đơn", "Ngày", f"MST {vai} (chuẩn)", f"Tên {vai}", "Mặt hàng", "Giá trị chưa thuế", "Thuế GTGT", "Tổng", "Tình trạng hoạt động", "Cơ quan thuế quản lý"),
             dong, (6, 12, 12, 17, 46, 30, 16, 14, 16, 28, 30), (6, 7, 8))

    # GĐ2: chênh lệch từng hóa đơn
    chenh, tom_tat = [], {}
    for chieu in ("MUA", "BAN"):
        a = [dict(so=tv.so_hd(x["So_HD"]), mst=khoa(x["MST_DoiTac_chuan"]), ngay=x["Ngay_HD"], gt=x["GT_chua_thue"] or x["Tong_TT"],
                  ten=x["Ten_NB"] if chieu == "MUA" else x["Ten_NM"]) for x in hd if x["Chieu"] == chieu and x["Tinh_vao_tong"] == "Có"]
        b = [dict(so=x["So_HD"], mst=khoa(x["MST_chuan"]), ngay=x["Ngay_HD"], gt=x["GT_chua_thue"], thue=x["Thue_GTGT"], ten=x["Ten_DoiTac"]) for x in bk if x["Chieu"] == chieu]
        k = tv.ghep_hoa_don(a, b)
        for x in k["chi_hddt"]:
            chenh.append((chieu, "Chỉ có trên HĐĐT", x["so"], x["ngay"], bt6(x["mst"]), x["ten"], x["gt"], None, x["gt"]))
        for x in k["chi_bang_ke"]:
            chenh.append((chieu, "Chỉ có trên bảng kê", x["so"], x["ngay"], bt6(x["mst"]), x["ten"], None, x["gt"], -x["gt"]))
        for x, y in k["lech_tien"]:
            chenh.append((chieu, "Cùng hóa đơn, lệch tiền", x["so"], x["ngay"], bt6(x["mst"]), x["ten"], y["gt"], x["gt"], y["gt"] - x["gt"]))
        for x, y in k["ghi_nham_so"]:
            chenh.append((chieu, f"Bảng kê ghi nhầm số (HĐĐT số {y['so']})", x["so"], x["ngay"], bt6(x["mst"]), x["ten"], y["gt"], x["gt"], y["gt"] - x["gt"]))
        tom_tat[chieu] = {n: (len(v), sum((p[0] if isinstance(p, tuple) else p)["gt"] for p in v)) for n, v in k.items()}
    bang(wb, "Chenh_lech_HDDT_BK", f"CHÊNH LỆCH HĐĐT VÀ BẢNG KÊ TỪNG HÓA ĐƠN - MST {h.mst}",
         ("Chiều", "Loại chênh", "Số hóa đơn", "Ngày", "MST", "Tên đối tác", "Giá trị HĐĐT", "Giá trị bảng kê", "HĐĐT trừ bảng kê"),
         chenh, (8, 32, 12, 12, 17, 50, 18, 18, 18), (6, 7, 8), "Bảng kê gộp theo số, MST, ngày trước khi ghép. Chênh lệch cần xác minh, chưa phải kết luận.")

    # đối tác
    g = collections.OrderedDict()
    for x in hd:
        if x["Tinh_vao_tong"] != "Có":
            continue
        d = g.setdefault((x["Chieu"], bt6(x["MST_DoiTac_chuan"])), dict(ten=x["Ten_NB"] if x["Chieu"] == "MUA" else x["Ten_NM"], n=0, gt=0, nbk=0, gtbk=0))
        d["n"] += 1
        d["gt"] += x["GT_chua_thue"] or 0
    # bảng kê để trống MST: gán theo HĐĐT cùng chiều, số, ngày (chỉ khi một đối tác); không được thì tách theo tên
    theo_so = collections.defaultdict(set)
    for x in hd:
        if x["Tinh_vao_tong"] == "Có":
            theo_so[(x["Chieu"], tv.so_hd(x["So_HD"]), tv.ngay(x["Ngay_HD"]))].add(bt6(x["MST_DoiTac_chuan"]))
    trong = collections.Counter()
    for x in bk:
        m = bt6(x["MST_chuan"])
        bu = 0
        if not m:
            ung = theo_so.get((x["Chieu"], tv.so_hd(x["So_HD"]), tv.ngay(x["Ngay_HD"])), set())
            bu, m = (1, next(iter(ung))) if len(ung) == 1 and "" not in ung else (0, "")
            trong["gán theo HĐĐT" if m else "không gán được"] += 1
        d = g.setdefault((x["Chieu"], m or "Không có MST: " + x["Ten_DoiTac"]), dict(ten=x["Ten_DoiTac"], n=0, gt=0, nbk=0, gtbk=0))
        d["bu"] = d.get("bu", 0) + bu
        d["nbk"] += 1
        d["gtbk"] += x["GT_chua_thue"] or 0
    dong, ncc_f0 = [], []
    for i, ((chieu, m), d) in enumerate(sorted(g.items(), key=lambda kv: (kv[0][0], -max(kv[1]["gt"], kv[1]["gtbk"]))), 1):
        vai = "Mua" if chieu == "MUA" else "Ban"
        nguon = f"Chung_{vai}" if d["n"] and d["nbk"] else f"HDDT_{vai}" if d["n"] else f"Bang_ke_{vai}"
        tt, cqt = tra(m)
        canh = "; ".join(f0.get(m.replace("-", ""), [])) if chieu == "MUA" and f0 is not None else ""
        if d.get("bu"):
            nguon += f" ({d['bu']} dòng bảng kê trống MST, gán theo HĐĐT)"
        dong.append((i, chieu, m, d["ten"], d["n"], d["gt"], d["nbk"], d["gtbk"], d["gt"] - d["gtbk"], nguon, tt, cqt, canh))
        if canh:
            ncc_f0.append((m, d["ten"], d["gt"], canh))
    bang(wb, "Tong_hop_doi_tac", f"TỔNG HỢP ĐỐI TÁC - {h.ten} - MST {h.mst} - kỳ {ky}",
         ("STT", "Chiều", "MST (chuẩn)", "Tên đối tác", "Số HĐĐT", "Tiền chưa thuế HĐĐT", "Số dòng bảng kê", "Tiền chưa thuế bảng kê", "Chênh", "Ghi chú nguồn",
          "Tình trạng hoạt động", "Cơ quan thuế quản lý", "Cảnh báo rủi ro (F0)"),
         dong, (14, 7, 17, 50, 10, 18, 10, 18, 16, 16, 34, 30, 44))
    ws = wb["Tong_hop_doi_tac"]
    cuoi = ws.max_row
    for chieu in ("MUA", "BAN"):
        r = ws.max_row + 1
        ws.cell(r, 1, f"Tổng {chieu}")
        for c in range(5, 10):
            ws.cell(r, c, f'=SUMIFS({L(c)}4:{L(c)}{cuoi},$B$4:$B${cuoi},"{chieu}")').number_format = "#,##0"
        for c in range(1, 10):
            ws.cell(r, c).font = Font(name="Times New Roman", size=10, bold=True)

    # GĐ3: trạng thái và rủi ro
    tt_ncc = collections.defaultdict(lambda: [0, 0.0])
    for r in dong:
        if r[1] == "MUA":
            tt_ncc[r[10]][0] += 1
            tt_ncc[r[10]][1] += r[5]
    canh_nnt = K1.tra_canh_bao(h)
    ws = bang(wb, "Tong_hop_trang_thai_rui_ro", f"TỔNG HỢP TRẠNG THÁI VÀ CẢNH BÁO - {h.ten} - MST {h.mst}",
              ("Trạng thái người bán (theo danh bạ)", "Số người bán", "Tiền mua chưa thuế (HĐĐT)"),
              sorted(((k, v[0], v[1]) for k, v in tt_ncc.items()), key=lambda r: -r[2]), (60, 18, 24, 60), (1, 2), canh_nnt)
    r = ws.max_row + 2
    for text in ("NGƯỜI BÁN TRÙNG SHEET F0", f"Sổ cảnh báo sửa ngày {ngay_f0}" if ngay_f0 else "CHƯA TRA: không có sổ cảnh báo"):
        ws.cell(r, 1, text).font = Font(name="Times New Roman", size=10, bold=True)
        r += 1
    for row in ([("MST", "Tên", "Tiền mua", "Công văn")] + ncc_f0 if ncc_f0 else [("Không có người bán nào trùng sheet F0" if f0 is not None else "",)]):
        for c, v in enumerate(row, 1):
            o = ws.cell(r, c, v)
            o.font = Font(name="Times New Roman", size=10)
            if isinstance(v, float):
                o.number_format = "#,##0"
        r += 1
    r += 1
    ws.cell(r, 1, "NGƯỜI BÁN CẦN KIỂM TRA TRỌNG TÂM (trạng thái khác đang hoạt động)").font = Font(name="Times New Roman", size=10, bold=True)
    for x in dong:
        if x[1] == "MUA" and x[10] not in (HOAT_DONG, "Không có trong danh bạ", "Chưa tra (không có danh bạ)") and "đã hoàn thành thủ tục" not in x[10]:
            r += 1
            for c, v in enumerate((x[2], x[3], x[5], x[10]), 1):
                o = ws.cell(r, c, v)
                o.font = Font(name="Times New Roman", size=10)
                if isinstance(v, float):
                    o.number_format = "#,##0"
    for s in wb.worksheets:
        s.page_setup.orientation, s.page_setup.paperSize = "landscape", 8
        s.page_setup.fitToWidth, s.page_setup.fitToHeight = 1, 0
        s.sheet_properties.pageSetUpPr.fitToPage = True
    dich.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dich)
    print("tệp:", dich)
    print("HĐĐT", len(hd), "| bảng kê", len(bk), "| đối tác", len(dong), "| chênh từng hóa đơn", len(chenh))
    for chieu, v in tom_tat.items():
        print(" ", chieu, {n: (a, f"{b:,.0f}") for n, (a, b) in v.items()})
    print("bảng kê trống MST:", dict(trong))
    print("trạng thái người bán:", {k: (v[0], f"{v[1]:,.0f}") for k, v in tt_ncc.items()})
    print("người bán trùng F0:", [(a, b, f"{c:,.0f}") for a, b, c, _ in ncc_f0])
    print(canh_nnt, "| nguồn thiếu:", h.thieu or "không")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(sys.argv[1:])
