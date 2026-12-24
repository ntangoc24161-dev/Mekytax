"""Phiếu người bán chưa tra được trạng thái (để cán bộ điền tạm và kết xuất danh bạ bổ sung).

    python ncc_chua_tra.py <cau_hinh_ho_so.json>

Ghi NCC_chua_tra_duoc_<MST>.xlsx vào thư mục 3.2 của hồ sơ. Chạy lại giữ nguyên phần cán bộ đã điền (bản cũ vào sao-luu).
Giá trị tạm chỉ dùng trong tệp nội bộ; bản gửi công ty chỉ ghi trạng thái lấy từ danh bạ.
"""
import datetime as dt
import shutil
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.dont_write_bytecode = True
D = Path(__file__).resolve().parent
sys.path[:0] = [str(D), str(D.parents[1] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts")]
import danh_ba as DB  # noqa: E402
import quy_tac as Q  # noqa: E402
from kq2_chung import DuLieu  # noqa: E402

COT = ["STT", "MST", "Tên người bán", "Số hóa đơn", "Giá trị chưa thuế", "Thuế GTGT", "Các năm mua", "Thuộc F0", "Ghi chú MST",
       "Trạng thái tạm", "Ngày đổi trạng thái", "Nguồn, ngày tra", "Trạng thái theo danh bạ"]


def nguoi_ban(d):
    bk = [x for x in d.bang_ke if x["chieu"] == "MUA"]
    co = {(x["mst"], Q.tv.so_hd(x["so"])) for x in bk}
    ra = {}
    for x in bk + [x for x in d.hddt if x["chieu"] == "MUA" and (x["mst"], x["so"]) not in co]:
        r = ra.setdefault(x["mst"] or x["ten"], dict(mst=x["mst_hien"], ten=x["ten"], hd=set(), gt=0.0, thue=0.0, nam=set()))
        r["hd"].add((Q.tv.so_hd(x["so"]), x["ngay"]))
        r["gt"] += x["gt"]
        r["thue"] += x["thue"]
        r["nam"].add(x["nam"])
    return ra


def main(argv=None):
    d = DuLieu((argv or sys.argv[1:])[0])
    db, tam, f0 = d.danh_ba or {}, d.trang_thai_tam, d.f0 or {}
    ncc = nguoi_ban(d)
    # còn thiếu trong danh bạ, hoặc đã từng được điền tạm (giữ lại để đối chiếu)
    ds = sorted(((k, r) for k, r in ncc.items() if k not in db or k in tam), key=lambda a: (a[0] in db, -a[1]["gt"]))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Chua_tra_duoc"
    thieu = sum(k not in db for k, _ in ds)
    ws.append([f"NGƯỜI BÁN CHƯA TRA ĐƯỢC TRẠNG THÁI - {d.h.ten}"])
    ws.append([f"Còn thiếu {thieu}/{len(ncc)} người bán. Chỉ điền ba cột vàng. Giá trị tạm không đưa vào bản gửi công ty. Dòng đỏ: thuộc sheet F0."])
    ws.append([])
    ws.append(COT)
    for i, (k, r) in enumerate(ds, 1):
        t = tam.get(k, {})
        sai = "" if len(r["mst"].replace("-", "")) in (10, 13) else "MST sai độ dài: sửa theo hóa đơn gốc"
        theo = Q.trang_thai(db[k]) if k in db else ""
        if theo and t and t["tt"].lower() != theo.lower():
            theo += " (KHÁC giá trị tạm)"
        ws.append([i, r["mst"], r["ten"], len(r["hd"]), round(r["gt"]), round(r["thue"]), ", ".join(map(str, sorted(r["nam"]))),
                   "Có" if k in f0 else "", sai, t.get("tt"), t.get("ngay"), t.get("nguon"), theo])
    v = Side(style="thin", color="A6A6A6")
    for row in ws.iter_rows():
        for c in row:
            do = c.row > 4 and row[7].value == "Có"
            c.font = Font(name="Times New Roman", size=10 if c.row > 1 else 13, bold=c.row in (1, 4), color="C00000" if do else "000000")
            if c.row >= 4:
                c.border = Border(left=v, right=v, top=v, bottom=v)
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if c.column in (5, 6):
                    c.number_format = "#,##0"
                if c.column == 2:
                    c.number_format = "@"
                if c.column == 11:
                    c.number_format = "dd/mm/yyyy"
                if c.row > 4 and c.column in (10, 11, 12):
                    c.fill = PatternFill("solid", fgColor="FFF2CC")
    for col, w in zip("ABCDEFGHIJKLM", (6, 16, 52, 10, 16, 14, 28, 8, 24, 30, 14, 26, 32)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "D5"
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    thu = DB.thu_muc(d.h.goc) or d.h.kq
    p = thu / DB.TEN_TAM.format(mst=d.h.mst)
    if p.exists():
        luu = thu / "sao-luu"
        luu.mkdir(exist_ok=True)
        # tên ngắn: đường dẫn hồ sơ trên ổ G dài, vượt 260 ký tự của Windows thì không ghi được
        dich = luu / f"NCC_{d.h.mst}_{dt.datetime.now():%y%m%d_%H%M}.xlsx"
        try:
            shutil.copy2(p, dich)
        except OSError:  # ổ Google Drive ảo đôi khi từ chối CopyFile2: đọc rồi ghi
            dich.write_bytes(p.read_bytes())
    wb.save(p)
    print(f"{p.name}: thiếu {thieu}/{len(ncc)} người bán | có giá trị tạm {len(tam)}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
