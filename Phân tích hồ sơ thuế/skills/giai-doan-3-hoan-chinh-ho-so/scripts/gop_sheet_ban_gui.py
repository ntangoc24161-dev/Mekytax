"""Gộp mọi sheet bổ sung của bản gửi công ty vào các sheet nội dung chính (A-F), đánh lại số câu theo nhóm.

    python gop_sheet_ban_gui.py <cau_hinh_ho_so.json> --ver v7

Chạy SAU mọi bước bổ sung, trước doi_chieu_cau_hoi.py. Đọc bản gửi hiện hành theo `tep_ket_qua.kq3_ban_gui`,
ghi bản mới (không ghi đè), giữ nguyên từng dòng, dòng tô đỏ và công thức cộng.
"""
import argparse
import json
import re
import sys
from copy import copy
from pathlib import Path

import openpyxl

sys.dont_write_bytecode = True
D = Path(__file__).resolve().parent
sys.path.insert(0, str(D.parents[1] / "phan-tich-ho-so-thue" / "scripts" / "bo_dung"))
import ban_gui as BG  # noqa: E402

NHOM_THEO_TEN = (("giá trị gia tăng", "A"), ("doanh thu", "B"), ("giá vốn", "C"), ("thanh toán", "D"), ("lao động", "E"))


def khoa_nhom(ten):
    t = str(ten).lower()
    return next((k for s, k in NHOM_THEO_TEN if s in t), "F")


def doc_bang(ws, so):
    """Các bảng của câu `so` trên một sheet: [(cot, dong, tong, ghi_chu)] và {mã dòng cũ: dòng tô đỏ}."""
    rows = list(ws.iter_rows())
    bang, do, ghi_chu, i, dang_cau = [], set(), None, 0, None
    co_phan = any(str(r[0].value or "").startswith("PHẦN ") for r in rows)
    while i < len(rows):
        v = str(rows[i][0].value or "")
        m = re.match(r"PHẦN \d+ - CÂU (\d+)\.", v)
        if m:
            dang_cau, ghi_chu = int(m[1]), None
        elif v == "Mã dòng":
            cot_idx = [c for c, x in enumerate(rows[i]) if x.value not in (None, "")]
            du_lieu = cot_idx[1:-2]
            cot = tuple(rows[i][c].value for c in du_lieu)
            dong, tong, j = [], set(), i + 1
            while j < len(rows) and re.match(rf"{so}(BS)?\.\d+$", str(rows[j][0].value or "")):
                ma = str(rows[j][0].value)
                dong.append((ma, tuple(rows[j][c].value for c in du_lieu)))
                if str(rows[j][0].fill.fgColor.rgb).upper().endswith("F4CCCC"):
                    do.add(ma)
                j += 1
            if dong and j < len(rows) and str(rows[j][0].value or "") == "Cộng":
                tong = {k for k, c in enumerate(du_lieu) if str(rows[j][c].value or "").startswith("=SUM(")}
            if dong and (not co_phan or dang_cau == so):
                bang.append((cot, dong, tong, ghi_chu))
            ghi_chu, i = None, j
            continue
        elif v and not re.match(r"(\d+\.\d+$|Cộng$|CÂU )", v):
            ghi_chu = v
        i += 1
    return bang, do


def doc_cau(wb):
    ra = []
    for r in wb["Danh_muc_cau_hoi"].iter_rows(min_row=4):
        if not str(r[0].value or "").isdigit():
            continue
        so = int(r[0].value)
        o = dict(so_cu=so, nhom=khoa_nhom(r[1].value), noi_dung=str(r[2].value), so_tien=r[3].value, cach_hieu=r[4].value,
                 chung_tu=r[5].value, bang=[], do=set())
        for ws in wb.worksheets:
            if ws.title in ("Huong_dan", "Danh_muc_cau_hoi"):
                continue
            bang, do = doc_bang(ws, so)
            if not co_phan_cua(ws) and bang:  # sheet bổ sung: dòng ghi chú đầu sheet chỉ là tên công ty
                bang = [(c, d, t, g if g and "trạng thái" in g else None) for c, d, t, g in bang]
            o["bang"] += bang
            o["do"] |= do
        if not o["bang"]:
            raise SystemExit(f"Câu {so}: không đọc được bảng nào")
        ra.append(o)
    return ra


def co_phan_cua(ws):
    return any(str(c.value or "").startswith("PHẦN ") for c in ws["A"])


def dung(vao, ra):
    cu = openpyxl.load_workbook(vao)
    cau = doc_cau(cu)
    tong_dong = sum(len(d) for q in cau for _, d, _, _ in q["bang"])
    cau.sort(key=lambda q: (q["nhom"], q["so_cu"]))
    for i, q in enumerate(cau, 1):
        q["so"] = i
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    giu = {}
    for ten in ("Huong_dan", "Danh_muc_cau_hoi"):
        giu[ten] = wb.create_sheet(ten)
        a, b = cu[ten], giu[ten]
        for row in a.iter_rows():
            for x in row:
                if ten == "Danh_muc_cau_hoi" and x.row > 3:
                    continue
                y = b.cell(x.row, x.column, x.value)
                if x.has_style:
                    y.font, y.fill, y.border = copy(x.font), copy(x.fill), copy(x.border)
                    y.alignment, y.number_format = copy(x.alignment), x.number_format
        for k, c in a.column_dimensions.items():
            b.column_dimensions[k].width = c.width
        for m in a.merged_cells.ranges:
            if ten != "Danh_muc_cau_hoi" or m.min_row <= 3:
                b.merge_cells(str(m))
        for attr in ("orientation", "paperSize", "fitToWidth", "fitToHeight"):
            setattr(b.page_setup, attr, getattr(a.page_setup, attr))
        b.sheet_properties.pageSetUpPr.fitToPage = True
    do, vi_tri = set(), {}
    for k, (ten, tieu_de) in BG.NHOM.items():
        ds = [q for q in cau if q["nhom"] == k]
        if not ds:
            continue
        for q in ds:
            q["noi_dung"] = re.sub(r"(các cá nhân ở|theo từng dòng ở) sheet [A-Z]_\w+(, câu \d+)?", rf"\1 sheet {ten}, câu {q['so']}", q["noi_dung"])
            n, bang = 0, []
            for cot, dong, tong, ghi_chu in q["bang"]:
                moi = []
                for ma, gt in dong:
                    n += 1
                    if ma in q["do"]:
                        do.add(f"{q['so']}.{n}")
                    moi.append(gt)
                bang.append((cot, moi, tong, ghi_chu))
            q["bang"] = bang
        BG._sheet_nhom(wb, ten, tieu_de, ds)
        vi_tri.update({q["so"]: (ten, q["dong_dau"]) for q in ds})
        ws = wb[ten]
        for row in ws.iter_rows():
            if str(row[0].value or "") in do:
                for x in row:
                    f = copy(x.font)
                    f.color = "C00000"
                    x.font = f
                    x.fill = openpyxl.styles.PatternFill("solid", fgColor="F4CCCC")
        ws.freeze_panes = "B2"
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.center.text = cu.worksheets[2].oddFooter.center.text
    dm = wb["Danh_muc_cau_hoi"]
    for i, q in enumerate(cau):
        r, (sheet, dong_dau) = 4 + i, vi_tri[q["so"]]
        nd = q["noi_dung"]
        for c, v in enumerate((q["so"], BG.NHOM[q["nhom"]][1].capitalize(), nd, q["so_tien"], q["cach_hieu"], q["chung_tu"],
                               f"{sheet[0]} - câu {q['so']}", None, None), 1):
            BG.o(dm, r, c, v)
        dm.cell(r, 7).hyperlink = f"#'{sheet}'!A{dong_dau}"
        dm.row_dimensions[r].height = 15 * max(2, 1 + len(nd) // 85) + 4
    dm.freeze_panes, dm.print_title_rows = "A4", "3:3"
    assert tong_dong == sum(q["so_dong"] for q in cau), "Số dòng sau khi gộp khác trước khi gộp"
    wb.save(ra)
    return cau, tong_dong, len(do)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cau_hinh")
    ap.add_argument("--ver", required=True)
    a = ap.parse_args(argv)
    p = Path(a.cau_hinh)
    cfg = json.loads(p.read_text(encoding="utf-8-sig"))
    vao = p.parent / cfg["tep_ket_qua"]["kq3_ban_gui"]
    ra = vao.with_name(re.sub(r"_[vt]\d+$", "", vao.stem) + f"_{a.ver}.xlsx")
    if ra.exists():
        raise SystemExit(f"Đã có tệp: {ra.name}")
    cau, dong, do = dung(vao, ra)
    cfg["tep_ket_qua"]["kq3_ban_gui"] = ra.name
    p.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"{ra.name} | câu {len(cau)} | dòng {dong} | dòng tô đỏ {do}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
