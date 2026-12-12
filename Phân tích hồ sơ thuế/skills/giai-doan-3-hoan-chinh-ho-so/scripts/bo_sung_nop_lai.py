"""Bổ sung phát hiện "công ty nộp lại tờ khai, BCTC" (BS02) vào KQ3, danh sách dấu hiệu và bản gửi công ty, tô đỏ.

    python bo_sung_nop_lai.py <cau_hinh_ho_so.json> --gui <bản gửi hiện hành.xlsx> --ver v6 [--ver-gui v2] [--moc YYYY-MM-DD]

Nguồn: mọi XML tờ khai trong hồ sơ (cùng bộ đọc với so_lan_nop.py). Làm trên bản sao của tệp hiện hành (theo
`tep_ket_qua` trong cấu hình), không ghi đè, không đổi số của các sheet cũ. Ghi chú đỏ vào quy tắc DT03 khi chênh
giá vốn sổ so BCTC của năm nào bằng đúng phần công ty điều chỉnh khi nộp lại BCTC năm đó.
"""
import argparse
import json
import re
import sys
from collections import defaultdict
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string

sys.dont_write_bytecode = True
D = Path(__file__).resolve().parent
sys.path[:0] = [str(D), str(D.parents[1] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts")]
import bo_sung_nhap_truoc as NT  # noqa: E402
import so_lan_nop as SL  # noqa: E402
from kq2_chung import N  # noqa: E402

DO, NEN_DO, DAM_DO = NT.DO, NT.NEN_DO, NT.DAM_DO
TEN_SHEET_KQ3 = "Nop_lai_to_khai"
TEN_SHEET_GUI = "G_Nop_lai_to_khai"
# chỉ tiêu chính từng loại; thuế TNDN phát sinh: [C9] mẫu TT80 (892), [C16] mẫu TT156 (03)
CHINH = {"GTGT": [("Tờ khai/23", "[23] Giá trị HHDV mua vào"), ("Tờ khai/25", "[25] Thuế GTGT được khấu trừ"),
                  ("Tờ khai/34", "[34] Doanh thu bán ra"), ("Tờ khai/35", "[35] Thuế GTGT bán ra"),
                  ("Tờ khai/40", "[40] Thuế GTGT còn phải nộp"), ("Tờ khai/43", "[43] Thuế còn được khấu trừ chuyển kỳ sau")],
         "TNDN": [("Tờ khai/A1", "[A1] Lợi nhuận kế toán trước thuế"), ("Tờ khai/C4", "[C4] Thu nhập tính thuế"), ("THUE", "Thuế TNDN phát sinh")],
         "BCTC": [("KQKD năm nay/01", "[01] Doanh thu bán hàng"), ("KQKD năm nay/11", "[11] Giá vốn hàng bán"),
                  ("KQKD năm nay/24", "[24] Chi phí quản lý kinh doanh"), ("KQKD năm nay/50", "[50] Lợi nhuận trước thuế")]}


def so(v):
    return f"{v:,.0f}".replace(",", ".")


def gia_tri(x, k):
    if k == "THUE":
        return x["ct"].get("Tờ khai/C9" if x["ma"] == "892" else "Tờ khai/C16")
    return x["ct"].get(k)


def doc(cfg, goc, ky):
    """Các kỳ nộp nhiều lần có chỉ tiêu chính thay đổi: [dict(loai, ky, lan, dau, cuoi, dong=[(tên, đầu, cuối)])]."""
    lan = defaultdict(list)
    for p in SL.tim_tep(goc, cfg):
        x = SL.doc(p)
        if x and (not x["mst"] or x["mst"][:10] == cfg["mst"][:10]):
            lan[(x["loai"], x["ky"])].append(x)
    ra = []
    for (loai, k), ds in sorted(lan.items(), key=lambda a: (list(CHINH).index(a[0][0]) if a[0][0] in CHINH else 9, a[0][1][-4:], a[0][1])):
        if loai not in CHINH or int(re.findall(r"\d{4}", k)[-1]) not in ky:
            continue
        uniq = {}
        for x in ds:
            uniq.setdefault((x["vet"], x["ngay"]), x)
        ds = sorted(uniq.values(), key=lambda x: (x["ngay"] or SL.dt.date.min, x["so_lan"], x["lan"] != "C", x["tep"]))
        if len(ds) < 2:
            continue
        dau, cuoi = ds[0], ds[-1]
        dong = [(ten, gia_tri(dau, kc) or 0, gia_tri(cuoi, kc) or 0) for kc, ten in CHINH[loai]]
        dong = [d for d in dong if d[1] != d[2]]
        if dong:
            ra.append(dict(loai=loai, ky=k, lan=len(ds), dau=dau, cuoi=cuoi, dong=dong))
    if not ra:
        raise SystemExit("Không có kỳ nào nộp lại làm đổi chỉ tiêu chính: không bổ sung gì")
    return ra


def tom_tat(ds, moc):
    thue = lambda loai, ten: sum(c - b for x in ds if x["loai"] == loai for t, b, c in x["dong"] if t == ten)
    gtgt, tndn = thue("GTGT", "[40] Thuế GTGT còn phải nộp"), thue("TNDN", "Thuế TNDN phát sinh")
    dem = {l: [x["ky"] for x in ds if x["loai"] == l] for l in CHINH}
    nam_nop = sorted({x["cuoi"]["ngay"].year for x in ds if x["cuoi"]["ngay"]})
    sau = [x for x in ds if moc and x["cuoi"]["ngay"] and x["cuoi"]["ngay"] >= moc]
    return dict(n=len(ds), gtgt=gtgt, tndn=tndn, tong=gtgt + tndn, dem=dem, nam_nop=nam_nop, sau=len(sau),
                theo="; ".join(f"{l} {len(v)} kỳ ({', '.join(v)})" for l, v in dem.items() if v))


def doi_chieu_dt03(ds, ws):
    """Năm có chênh giá vốn sổ so BCTC (DT03) bằng đúng phần điều chỉnh [11] khi nộp lại BCTC."""
    r = next((r for r in range(10, ws.max_row + 1) if ws.cell(r, 4).value == "DT03"), None)
    if r is None:
        return None, []
    gtri = str(ws.cell(r, 10).value or "")
    lech = {int(y): float(v.replace(".", "")) for y, v in re.findall(r"(\d{4}): [-\d.]+; (-?[\d.]+)", gtri)}
    trung = []
    for x in ds:
        if x["loai"] != "BCTC":
            continue
        y = int(x["ky"])
        for t, b, c in x["dong"]:
            if t.startswith("[11]") and y in lech and lech[y] and abs(abs(lech[y]) - abs(c - b)) <= 1:
                trung.append((y, lech[y], x["cuoi"]["ngay"]))
    return r, trung


def bang(ws, r0, ds, moc, ma=None, cot_tra_loi=()):
    cot = ["Mã dòng" if ma else "STT", "Loại", "Kỳ", "Số lần nộp", "Ngày nộp lần đầu", "Ngày nộp lần cuối", "Chỉ tiêu",
           "Lần đầu", "Lần cuối", "Chênh lệch (cuối trừ đầu)", *cot_tra_loi]
    for i, t in enumerate(cot, 1):
        NT.o(ws, r0, i, t, True, "FFFFFF", DAM_DO)
    r, i = r0, 0
    for x in ds:
        for t, b, c in x["dong"]:
            i, r = i + 1, r + 1
            v = [f"{ma}.{i}" if ma else i, x["loai"], x["ky"], x["lan"], x["dau"]["ngay"], x["cuoi"]["ngay"], t, b, c, c - b] + [None] * len(cot_tra_loi)
            for j, val in enumerate(v, 1):
                NT.o(ws, r, j, val, nen=NEN_DO if moc and x["cuoi"]["ngay"] and x["cuoi"]["ngay"] >= moc else None,
                     dang="dd/mm/yyyy" if j in (5, 6) else "#,##0" if j in (8, 9, 10) else None)
    for col, w in zip("ABCDEFGHIJKLMN", (9, 8, 10, 8, 12, 12, 36, 17, 17, 17, 40, 16, 30, 22)):
        ws.column_dimensions[col].width = w
    return r


def sheet_kq3(wb, h, ds, t, trung, moc, ky):
    if TEN_SHEET_KQ3 in wb.sheetnames:
        del wb[TEN_SHEET_KQ3]
    ws = wb.create_sheet(TEN_SHEET_KQ3)
    ws.sheet_properties.tabColor = DAM_DO
    NT.o(ws, 1, 1, f"BS02. CÔNG TY NỘP LẠI TỜ KHAI, BCTC - {h.ten} - MST {h.mst} - kỳ {ky}", True, DAM_DO, co=13, khung=False).alignment = Alignment(wrap_text=False)
    NT.o(ws, 2, 1, "Lần đầu so lần cuối, chỉ tiêu chính; chi tiết từng chỉ tiêu, từng lần ở tệp So_sanh_lan_nop. Nền đỏ: nộp từ mốc kiểm tra. "
                   "Là nội dung cần giải trình, chưa phải kết luận.", nghieng=True, khung=False).alignment = Alignment(wrap_text=False)
    r = bang(ws, 4, ds, moc, cot_tra_loi=("Ghi chú cán bộ",))
    r += 2
    NT.o(ws, r, 1, "Ảnh hưởng tới phát hiện đã có", True, DAM_DO, khung=False, co=11).alignment = Alignment(wrap_text=False)
    cau = [f"Tổng công ty tự điều chỉnh tăng: thuế GTGT còn phải nộp {so(t['gtgt'])}, thuế TNDN phát sinh {so(t['tndn'])}. "
           "Cần đối chiếu đã nộp số thuế tăng thêm và tiền chậm nộp chưa."]
    for y, v, n in trung:
        cau.append(f"DT03 năm {y}: chênh giá vốn sổ so BCTC {so(v)} bằng đúng phần công ty điều chỉnh [11] khi nộp lại BCTC ngày {n:%d/%m/%Y}. "
                   "KQ2, KQ3 v5 dùng BCTC lần đầu; so với BCTC nộp lại thì sổ khớp.")
    if t["dem"]["TNDN"]:
        cau.append(f"Tờ khai TNDN nộp lại các năm {', '.join(t['dem']['TNDN'])}: quy tắc dùng số tờ khai TNDN (lợi nhuận, thuế phát sinh) cần xem lại theo bản nộp cuối.")
    for i, c in enumerate(cau, 1):
        NT.o(ws, r + i, 1, c, khung=False).alignment = Alignment(wrap_text=False)
    ws.freeze_panes = "A5"
    return ws


def kq3(h, ds, t, trung_fn, moc, vao, ra):
    wb = openpyxl.load_workbook(vao)
    ws = wb["KQ3"]
    ky = f"{h.ky[0]}-{h.ky[-1]}"
    r_dt03, trung = trung_fn(ws)
    r = max(c.row for row in ws.iter_rows(min_col=4, max_col=4) for c in row if c.value) + 1
    vals = {"A": f"BS02|{h.mst}|{ky}", "B": "Bổ sung ngoài 80 quy tắc", "C": "BS", "D": "BS02",
            "E": "Công ty nộp lại tờ khai, BCTC làm thay đổi chỉ tiêu chính", "G": "NNT", "H": ky,
            "I": "Số kỳ nộp lại có chỉ tiêu chính thay đổi", "J": t["n"], "K": "Theo loại", "L": t["theo"],
            "M": f"Thuế GTGT còn phải nộp tăng {so(t['gtgt'])}; thuế TNDN phát sinh tăng {so(t['tndn'])}; lần nộp cuối trong các năm {', '.join(map(str, t['nam_nop']))}"
                 + (f"; {t['sau']} kỳ nộp từ mốc kiểm tra" if moc else "; chưa nhập mốc kiểm tra"),
            "N": "Mọi thay đổi chỉ tiêu chính", "O": "ĐÃ_CHẠY", "P": "Có phát hiện", "Q": "Chắc", "R": "Cao",
            "U": "GTGT, TNDN", "V": t["tong"], "Y": "Tờ khai XML các lần nộp; So_sanh_lan_nop",
            "AB": "Lý do điều chỉnh, ngày phát hiện sai sót, bút toán điều chỉnh sổ; đã nộp thuế tăng thêm và tiền chậm nộp chưa; số liệu KQ2, KQ3 đọc theo bản nộp cuối",
            "AC": "Tờ khai các lần, thuyết minh điều chỉnh, sổ cái sau điều chỉnh, chứng từ nộp thuế và tiền chậm nộp",
            "AF": f"Bổ sung theo yêu cầu cán bộ. Số tiền là thuế công ty tự điều chỉnh tăng, không cộng với quy tắc khác. Chi tiết ở sheet {TEN_SHEET_KQ3}",
            "AH": "Giải trình lý do nộp lại từng tờ khai, BCTC; cung cấp chứng từ nộp số thuế tăng thêm và tiền chậm nộp."}
    for col, v in vals.items():
        NT.o(ws, r, column_index_from_string(col), v, col in "DEPR", nen=NEN_DO, dang="#,##0" if col == "V" else None)
    for i in range(1, 40):
        if ws.cell(r, i).value is None:
            ws.cell(r, i).fill = PatternFill("solid", fgColor=NEN_DO)
    ws.auto_filter.ref = f"A9:AM{r}"
    if r_dt03 and trung:
        c = ws.cell(r_dt03, 32)
        them = " | Bổ sung BS02: " + "; ".join(f"{y}: chênh {so(v)} = phần công ty điều chỉnh khi nộp lại BCTC {n:%d/%m/%Y}" for y, v, n in trung) \
               + ". Theo BCTC nộp lại thì sổ khớp năm đó."
        c.value = (c.value or "") + them
        c.font = Font(name="Times New Roman", size=10, bold=True, color=DO)
        c.fill = PatternFill("solid", fgColor=NEN_DO)
    sheet_kq3(wb, h, ds, t, trung, moc, ky)
    wb.save(ra)
    return r, trung


def dau_hieu(ds, t, vao, ra):
    wb = openpyxl.load_workbook(vao)
    ws = wb.worksheets[0]
    r = ws.max_row + 2
    NT.o(ws, r, 1, "D. Bổ sung (BS02) - công ty nộp lại tờ khai, BCTC", True, DAM_DO, khung=False, co=11).alignment = Alignment(wrap_text=False)
    cot = ["STT", "Dấu hiệu", "Số liệu then chốt", "Mức", "Nhãn", "Điểm", "Số tiền liên quan", "Hướng kiểm tra", "Chứng từ cần xem", "Mã quy tắc", "Lưu ý"]
    for i, v in enumerate(cot, 1):
        NT.o(ws, r + 1, i, v, True, "FFFFFF", DAM_DO)
    vals = [1, "Công ty nộp lại tờ khai, BCTC làm thay đổi chỉ tiêu chính", f"{t['n']} kỳ: {t['theo']}", "Cao", "Chắc", None, t["tong"],
            "Lý do điều chỉnh; đã nộp thuế tăng thêm, tiền chậm nộp; đọc số theo bản cuối", "Tờ khai các lần, chứng từ nộp thuế", "BS02",
            "Chưa chấm điểm; số tiền là thuế tự điều chỉnh tăng"]
    for i, v in enumerate(vals, 1):
        NT.o(ws, r + 2, i, v, i == 2, nen=NEN_DO, dang="#,##0" if i == 7 else None)
    wb.save(ra)


def ban_gui(h, ds, t, moc, vao, ra):
    wb = openpyxl.load_workbook(vao)
    dm = wb["Danh_muc_cau_hoi"]
    cuoi = max(r for r in range(4, dm.max_row + 1) if isinstance(dm.cell(r, 1).value, (int, float)) or str(dm.cell(r, 1).value or "").isdigit())
    so_cau = int(dm.cell(cuoi, 1).value) + 1
    r = cuoi + 1
    if dm.cell(r, 1).value not in (None, ""):
        dm.insert_rows(r)
    ma = f"{so_cau}BS"
    chieu = lambda v: ("tăng " if v >= 0 else "giảm ") + f"{abs(round(v)):,}".replace(",", ".") + " đồng"
    vals = [so_cau, "Hồ sơ khai thuế nộp lại",
            f"Đề nghị giải trình việc nộp lại {t['n']} tờ khai, báo cáo tài chính ({t['theo']}): lý do điều chỉnh, ngày phát hiện sai sót, "
            "bút toán điều chỉnh sổ kế toán; đã nộp số thuế tăng thêm và tiền chậm nộp chưa. Trả lời theo từng dòng ở sheet " + TEN_SHEET_GUI + ".",
            abs(t["tong"]), f"Chênh lệch thuần {'tăng' if t['tong'] >= 0 else 'giảm'}: GTGT còn phải nộp {chieu(t['gtgt'])}, TNDN phát sinh {chieu(t['tndn'])}",
            "Tờ khai các lần nộp, thuyết minh điều chỉnh, sổ cái sau điều chỉnh, chứng từ nộp thuế và tiền chậm nộp", f"Sheet {TEN_SHEET_GUI}"]
    for c, v in enumerate(vals, 1):
        x = dm.cell(r, c, v)
        mau = dm.cell(cuoi, c)
        x.font = Font(name=mau.font.name or "Times New Roman", size=mau.font.size or 10, bold=True, color=DO)
        x.alignment, x.border = copy(mau.alignment), copy(mau.border)
        x.fill = PatternFill("solid", fgColor=NEN_DO)
        if c == 4:
            x.number_format = "#,##0"
    for c in (8, 9):
        dm.cell(r, c).border = copy(dm.cell(cuoi, c).border)
        dm.cell(r, c).fill = PatternFill("solid", fgColor=NEN_DO)
    dm.cell(r, 7).hyperlink = f"#'{TEN_SHEET_GUI}'!A5"
    dm.row_dimensions[r].height = 75
    if TEN_SHEET_GUI in wb.sheetnames:
        del wb[TEN_SHEET_GUI]
    ws = wb.create_sheet(TEN_SHEET_GUI)
    ws.sheet_properties.tabColor = DAM_DO
    NT.o(ws, 1, 1, f"GIẢI TRÌNH BỔ SUNG - CÂU {so_cau}: TỜ KHAI, BÁO CÁO TÀI CHÍNH NỘP LẠI", True, DAM_DO, co=13, khung=False).alignment = Alignment(wrap_text=False)
    NT.o(ws, 2, 1, f"{h.ten} - Mã số thuế {h.mst}. Số liệu lấy từ hồ sơ khai thuế điện tử, lần nộp đầu và lần nộp cuối. "
                   "Đề nghị trả lời từng dòng, giữ nguyên cột Mã dòng.", nghieng=True, khung=False).alignment = Alignment(wrap_text=False)
    r_cuoi = bang(ws, 4, ds, None, ma=ma, cot_tra_loi=("Lý do điều chỉnh", "Ngày phát hiện sai sót", "Đã nộp thuế tăng thêm, tiền chậm nộp (ngày, số tiền)", "Chứng từ kèm theo"))
    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A4:N{r_cuoi}"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    hd = wb["Huong_dan"]
    cau = "Nội dung tô đỏ là đề nghị giải trình bổ sung, trả lời chi tiết từng dòng."
    if not any(cau == hd.cell(i, 1).value for i in range(1, hd.max_row + 1)):
        NT.o(hd, hd.max_row + 2, 1, cau, True, DAM_DO, khung=False, co=11)
    wb.save(ra)
    return so_cau


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--gui", required=True)
    ap.add_argument("--ver", required=True)
    ap.add_argument("--ver-gui")
    ap.add_argument("--moc")
    a = ap.parse_args(argv)
    h = N.HoSo(a.cau_hinh)
    h.kiem_dung_ho_so()
    moc = SL.ngay(a.moc or h.cfg.get("moc_kiem_tra", ""))
    ds = doc(h.cfg, h.goc, h.ky)
    t = tom_tat(ds, moc)
    kq3_cu, dh_cu, gui_cu = h.tep_kq("kq3"), h.tep_kq("kq3_dau_hieu"), h.kq / a.gui
    if h.mst not in gui_cu.name or not gui_cu.is_file():
        raise SystemExit("Tên bản gửi phải chứa MST và tệp phải có")
    doi = lambda p, v: p.with_name(re.sub(r"_v\d+$", "", p.stem) + f"_{v}.xlsx")
    moi = [doi(kq3_cu, a.ver), doi(dh_cu, a.ver), doi(gui_cu, a.ver_gui or a.ver)]
    co = [p.name for p in moi if p.exists()]
    if co:
        raise SystemExit(f"Đã có tệp: {co}")
    dong, trung = kq3(h, ds, t, lambda ws: doi_chieu_dt03(ds, ws), moc, kq3_cu, moi[0])
    dau_hieu(ds, t, dh_cu, moi[1])
    cau = ban_gui(h, ds, t, moc, gui_cu, moi[2])
    cfg = json.loads(h.path.read_text(encoding="utf-8-sig"))
    cfg["tep_ket_qua"].update(kq3=moi[0].name, kq3_dau_hieu=moi[1].name, kq3_ban_gui=moi[2].name)
    h.path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("tệp:", [p.name for p in moi])
    print(f"{t['n']} kỳ | {t['theo']} | GTGT [40] tăng {so(t['gtgt'])} | TNDN phát sinh tăng {so(t['tndn'])} | dòng KQ3 {dong} | câu {cau}")
    for y, v, n in trung:
        print(f"DT03 {y}: chênh {so(v)} = phần điều chỉnh khi nộp lại BCTC {n:%d/%m/%Y}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
