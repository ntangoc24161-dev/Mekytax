"""Bổ sung phát hiện "ghi nhập kho trước ngày lập hóa đơn" vào KQ3, danh sách dấu hiệu và bản gửi công ty, tô đỏ để phân biệt.

    python bo_sung_nhap_truoc.py <cau_hinh_ho_so.json> --gui <bản gửi hiện hành.xlsx> --ver v2

Nguồn: sổ chi tiết TK 156 (nguon.so_chi_tiet). Làm trên bản sao của tệp hiện hành, không ghi đè, không đổi số của các sheet cũ.
"""
import argparse
import collections
import json
import re
import sys
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue" / "scripts"))
from kq2_chung import DuLieu, tv  # noqa: E402

NGUONG = 10_000_000
DO, NEN_DO, DAM_DO = "9C0006", "FFC7CE", "C00000"
CANH = Side(style="thin", color="C00000")
KE = Border(left=CANH, right=CANH, top=CANH, bottom=CANH)
TK_SHEET = "Nhap_truoc_ngay_hoa_don"


def doc_so(d):
    """[dict] chứng từ nhập kho từ 10 triệu có ngày ghi sổ trước ngày hóa đơn, theo sổ chi tiết TK 156."""
    bk = collections.defaultdict(list)
    for x in d.bang_ke:
        if x["chieu"] == "MUA":
            bk[(x["ngay"].year, x["so"], x["ngay"])].append(x)
    ra = []
    for y in d.ky:
        mau = d.h.nguon["so_chi_tiet"].replace("{nam}", str(y)).replace("{tk}", d.h.cfg.get("tk_kho", "156"))
        p = tv.tim(d.h.goc, mau)
        if not p:
            print(f"Chưa có sổ chi tiết kho năm {y}: không xét năm này")
            continue
        rows = tv.cac_sheet(p)[0][1]
        h = next(i for i, r in enumerate(rows[:20]) if tv.cot(r, "Diễn giải") is not None)
        H = rows[h]
        c = {k: tv.cot(H, v) for k, v in dict(ct="Số chứng từ", dg="Diễn giải", du="TK Đối Ứng", ps="Phát sinh", nhd="Ngày HD", shd="Số HD").items()}
        if None in c.values():
            print(f"{p.name}: thiếu cột {[k for k, v in c.items() if v is None]}: không xét năm {y}")
            continue
        g = collections.OrderedDict()
        for r in rows[h + 2:]:
            nct, nhd = tv.ngay(r[c["ct"]]), tv.ngay(r[c["nhd"]])
            if not nct or not nhd or not tv.chu(r[c["du"]]).startswith("331") or not tv.so_tien(r[c["ps"]]):
                continue
            k = (nct, tv.chu(r[c["ct"] + 1]), nhd, tv.so_hd(r[c["shd"]]))
            s = g.setdefault(k, dict(gt=0.0, dg=[]))
            s["gt"] += tv.so_tien(r[c["ps"]])
            s["dg"].append(tv.chu(r[c["dg"]]))
        for (nct, ct, nhd, shd), s in g.items():
            if nct >= nhd or s["gt"] < NGUONG:
                continue
            ung = collections.defaultdict(float)
            ten = {}
            for x in bk.get((nhd.year, shd, nhd), []):
                ung[x["mst"]] += x["gt"]
                ten[x["mst"]] = (x["mst_hien"], x["ten"])
            m = next((m for m, v in ung.items() if abs(v - s["gt"]) <= 1000), None)
            mst, nb = ten[m] if m is not None else ("", "")
            hang = "; ".join(dict.fromkeys(re.sub(r"\s*\(.*", "", t).strip() for t in s["dg"]))
            if not nb:
                nb = next((t[t.index("(") + 1:].rstrip(")") for t in s["dg"] if "(" in t), "")
            ra.append(dict(y=y, ct=ct, shd=shd, nct=nct, nhd=nhd, ngay=(nhd - nct).days, mst=mst, nb=nb, hang=hang[:120], gt=round(s["gt"])))
    if not ra:
        raise SystemExit("Không có chứng từ ghi nhập trước ngày hóa đơn: không bổ sung gì")
    return sorted(ra, key=lambda x: (x["nct"], x["ct"]))


def o(ws, r, c, v, dam=False, mau=DO, nen=None, dang=None, co=10, nghieng=False, khung=True):
    x = ws.cell(r, c, v)
    x.font = Font(name="Times New Roman", size=co, bold=dam, italic=nghieng, color=mau)
    x.alignment = Alignment(wrap_text=True, vertical="top")
    if khung:
        x.border = KE
    if nen:
        x.fill = PatternFill("solid", fgColor=nen)
    if dang:
        x.number_format = dang
    return x


def sheet_ds(wb, ten, h, ds, tieu_de, ghi_chu, ma=None, noi_bo=True):
    if ten in wb.sheetnames:
        del wb[ten]
    ws = wb.create_sheet(ten)
    ws.sheet_properties.tabColor = DAM_DO
    o(ws, 1, 1, tieu_de, True, DAM_DO, co=13, khung=False).alignment = Alignment(wrap_text=False)
    o(ws, 2, 1, ghi_chu, nghieng=True, khung=False).alignment = Alignment(wrap_text=False)
    cot = (["Mã dòng"] if ma else ["STT"]) + ["Chứng từ nhập", "Số hóa đơn", "Ngày ghi nhập", "Ngày hóa đơn", "Số ngày sớm", "MST người bán", "Người bán", "Mặt hàng",
                                              "Giá trị chưa thuế", "Ngày hàng thực nhập (công ty ghi)", "Giải trình của công ty", "Chứng từ kèm theo"]
    for i, t in enumerate(cot, 1):
        o(ws, 4, i, t, True, "FFFFFF", DAM_DO)
    for i, x in enumerate(ds, 1):
        v = [f"{ma}.{i}" if ma else i, x["ct"], x["shd"], x["nct"], x["nhd"], x["ngay"], x["mst"], x["nb"], x["hang"], x["gt"], None, None, None]
        for c, val in enumerate(v, 1):
            o(ws, 4 + i, c, val, dang="dd/mm/yyyy" if c in (4, 5) else "#,##0" if c == 10 else "@" if c in (2, 3, 7) else None)
    cuoi = 4 + len(ds)
    o(ws, cuoi + 1, 1, "Cộng", True)
    o(ws, cuoi + 1, 10, f"=SUBTOTAL(9,J5:J{cuoi})", True, dang="#,##0")
    for col, w in zip("ABCDEFGHIJKLM", (9, 14, 12, 13, 13, 10, 16, 46, 30, 18, 20, 40, 22)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B5"
    ws.auto_filter.ref = f"A4:M{cuoi}"
    ws.print_title_rows = "4:4"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def tom_tat(d, ds):
    so = lambda v: f"{v:,}".replace(",", ".")
    theo = "; ".join(f"{y}: {sum(1 for x in ds if x['y'] == y)} lần, {so(sum(x['gt'] for x in ds if x['y'] == y))}" for y in d.ky)
    return dict(n=len(ds), tong=sum(x["gt"] for x in ds), theo=theo, max=max(x["ngay"] for x in ds), tren30=sum(1 for x in ds if x["ngay"] > 30),
                trung_vi=sorted(x["ngay"] for x in ds)[len(ds) // 2])


def kq3(d, ds, t, vao, ra):
    wb = openpyxl.load_workbook(vao)
    ws = wb["KQ3"]
    r = max(c.row for row in ws.iter_rows(min_col=4, max_col=4) for c in row if c.value) + 1
    ky = f"{d.ky[0]}-{d.ky[-1]}"
    muc = "Cao"
    vals = {"A": f"BS01|{d.h.mst}|{ky}", "B": "Bổ sung ngoài 80 quy tắc", "C": "BS", "D": "BS01", "E": "Ghi nhập kho trước ngày lập hóa đơn mua (từ 10 triệu đồng)",
            "G": "NNT", "H": ky, "I": "Số lần ghi nhập trước ngày hóa đơn", "J": t["n"], "K": "Theo năm", "L": t["theo"],
            "M": f"Sớm trung vị {t['trung_vi']} ngày, nhiều nhất {t['max']} ngày, {t['tren30']} lần trên 30 ngày", "N": "Từ 10 triệu đồng mỗi chứng từ",
            "O": "ĐÃ_CHẠY", "P": "Có phát hiện", "Q": "Sơ bộ", "R": muc, "U": "GTGT, TNDN", "V": t["tong"], "Y": "Sổ chi tiết TK 156; bảng kê mua vào",
            "AB": "Đối chiếu phiếu nhập, giao nhận, vận chuyển với ngày hóa đơn; kiểm hàng đã xuất bán trước ngày hóa đơn hay chưa",
            "AC": "Phiếu nhập kho, biên bản giao nhận, phiếu cân, chứng từ vận chuyển, hợp đồng, phiếu xuất kho liên quan",
            "AF": f"Bổ sung theo yêu cầu cán bộ, mức do cán bộ xem lại. Chưa phải kết luận. Chi tiết ở sheet {TK_SHEET}. Số tiền không cộng với quy tắc khác",
            "AH": "Giải trình thêm vì sao ghi nhập kho trước ngày hóa đơn, ngày hàng thực nhập và chứng từ làm căn cứ ghi sổ."}
    for col, v in vals.items():
        c = o(ws, r, openpyxl.utils.column_index_from_string(col), v, col in "DEPR", nen=NEN_DO, dang="#,##0" if col == "V" else None)
        c.border = Border(left=CANH, right=CANH, top=CANH, bottom=CANH)
    for i in range(1, 40):
        if ws.cell(r, i).value is None:
            ws.cell(r, i).fill = PatternFill("solid", fgColor=NEN_DO)
    ws.auto_filter.ref = f"A9:AM{r}"
    sheet_ds(wb, TK_SHEET, d.h, ds, f"BS01. GHI NHẬP KHO TRƯỚC NGÀY LẬP HÓA ĐƠN - {d.h.ten} - MST {d.h.mst} - kỳ {ky}",
             "Theo sổ chi tiết TK 156, từ 10 triệu đồng mỗi chứng từ. Là nội dung cần giải trình, chưa phải kết luận vi phạm.")
    wb.save(ra)
    return r


def dau_hieu(d, ds, t, vao, ra):
    wb = openpyxl.load_workbook(vao)
    ws = wb.worksheets[0]
    r = ws.max_row + 2
    o(ws, r, 1, "C. Bổ sung (BS01) - đề nghị công ty giải trình thêm", True, DAM_DO, khung=False, co=11).alignment = Alignment(wrap_text=False)
    cot = ["STT", "Dấu hiệu", "Số liệu then chốt", "Mức", "Nhãn", "Điểm", "Số tiền liên quan", "Hướng kiểm tra", "Chứng từ cần xem", "Mã quy tắc", "Lưu ý"]
    for i, v in enumerate(cot, 1):
        o(ws, r + 1, i, v, True, "FFFFFF", DAM_DO)
    vals = [1, "Ghi nhập kho trước ngày lập hóa đơn mua", f"{t['n']} lần ({t['theo']}). Sớm nhiều nhất {t['max']} ngày", "Cao", "Sơ bộ", None, t["tong"],
            "Đối chiếu ngày hàng thực nhập với ngày hóa đơn", "Phiếu nhập kho, giao nhận, vận chuyển, hợp đồng", "BS01", "Chưa chấm điểm; xem chi tiết ở KQ3"]
    for i, v in enumerate(vals, 1):
        o(ws, r + 2, i, v, i == 2, nen=NEN_DO, dang="#,##0" if i == 7 else None)
    wb.save(ra)


def ban_gui(d, ds, t, vao, ra):
    wb = openpyxl.load_workbook(vao)
    dm = wb["Danh_muc_cau_hoi"]
    dong = next((r for r in range(4, dm.max_row + 1) if "trước ngày lập hóa đơn" in str(dm.cell(r, 3).value or "") and "ghi nhập" in str(dm.cell(r, 3).value)), None)
    if dong is None:
        raise SystemExit("Bản gửi không có câu về ghi nhập trước ngày hóa đơn")
    so = dm.cell(dong, 1).value
    ma = f"{so}BS"
    dm.cell(dong, 3).value = (f"Đề nghị giải trình thêm: {t['n']} lần ghi nhập kho trước ngày lập hóa đơn (khoản từ 10 triệu đồng): ngày hàng thực nhập, chứng từ làm căn cứ ghi sổ, "
                              "lý do người bán lập hóa đơn sau, hàng đã xuất bán trước ngày hóa đơn hay chưa. Trả lời theo từng dòng ở sheet giải trình bổ sung.")
    dm.cell(dong, 4).value, dm.cell(dong, 4).number_format = t["tong"], "#,##0"
    dm.cell(dong, 6).value = "Phiếu nhập kho, biên bản giao nhận, phiếu cân, chứng từ vận chuyển, hợp đồng, phiếu xuất kho liên quan"
    ten_sheet = "Giai_trinh_bo_sung"
    dm.cell(dong, 7).value = f"Sheet {ten_sheet}"
    dm.cell(dong, 7).hyperlink = f"#'{ten_sheet}'!A5"
    for c in range(1, 10):
        x = dm.cell(dong, c)
        f = copy(x.font)
        x.font = Font(name=f.name, size=f.size, bold=True, color=DO)
        x.fill = PatternFill("solid", fgColor=NEN_DO)
    dm.row_dimensions[dong].height = 62
    # đánh dấu phần cũ của câu này trong sheet nội dung
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_col=1):
            c = row[0]
            if isinstance(c.value, str) and re.match(rf"PHẦN \d+ - CÂU {so}\.", c.value):
                c.fill = PatternFill("solid", fgColor=DAM_DO)
                if "bổ sung" not in c.value:
                    c.value += f" (Danh sách đầy đủ và phần trả lời: sheet {ten_sheet}.)"
                    ws.row_dimensions[c.row].height = 36
    sheet_ds(wb, ten_sheet, d.h, ds, f"GIẢI TRÌNH BỔ SUNG - CÂU {so}: GHI NHẬP KHO TRƯỚC NGÀY LẬP HÓA ĐƠN",
             "Theo sổ chi tiết TK 156 của công ty. Giá trị chưa gồm thuế GTGT. Đề nghị trả lời từng dòng, giữ nguyên cột Mã dòng.", ma=ma, noi_bo=False)
    hd = wb["Huong_dan"]
    cau = "Nội dung tô đỏ là đề nghị giải trình bổ sung, trả lời chi tiết từng dòng."
    if not any(cau == hd.cell(r, 1).value for r in range(1, hd.max_row + 1)):
        o(hd, hd.max_row + 2, 1, cau, True, DAM_DO, khung=False, co=11)
    wb.save(ra)
    return so


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--gui", required=True)
    ap.add_argument("--ver", required=True)
    a = ap.parse_args(argv)
    d = DuLieu(a.cau_hinh)
    ds = doc_so(d)
    t = tom_tat(d, ds)
    kq3_cu, dh_cu = d.h.tep_kq("kq3"), d.h.tep_kq("kq3_dau_hieu")
    gui_cu = d.h.kq / a.gui
    if d.h.mst not in gui_cu.name or not gui_cu.is_file():
        raise SystemExit("Tên bản gửi phải chứa MST và tệp phải có")
    doi = lambda p: p.with_name(re.sub(r"_v\d+$", "", p.stem) + f"_{a.ver}.xlsx")
    moi = [doi(kq3_cu), doi(dh_cu), doi(gui_cu)]
    co = [p.name for p in moi if p.exists()]
    if co:
        raise SystemExit(f"Đã có tệp: {co}")
    dong = kq3(d, ds, t, kq3_cu, moi[0])
    dau_hieu(d, ds, t, dh_cu, moi[1])
    cau = ban_gui(d, ds, t, gui_cu, moi[2])
    cfg = json.loads(d.h.path.read_text(encoding="utf-8-sig"))
    cfg["tep_ket_qua"].update(kq3=moi[0].name, kq3_dau_hieu=moi[1].name, kq3_ban_gui=moi[2].name)
    d.h.path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print("tệp:", [p.name for p in moi])
    print(f"{t['n']} lần, {t['tong']:,} | {t['theo']} | sớm nhất {t['max']} ngày, trên 30 ngày {t['tren30']} | thiếu MST người bán {sum(1 for x in ds if not x['mst'])} | dòng KQ3 {dong} | câu {cau}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
