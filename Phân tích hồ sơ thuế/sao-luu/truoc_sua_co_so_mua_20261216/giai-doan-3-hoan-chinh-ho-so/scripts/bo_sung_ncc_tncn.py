"""Bổ sung chi tiết (1) hóa đơn của người bán bất thường và (2) người lao động có thu nhập nhiều nơi vào KQ3 và bản gửi.

    python bo_sung_ncc_tncn.py <cau_hinh_ho_so.json>

Chạy sau lap_kq3.py, bo_dung/chay.py và bo_sung_nop_lai.py, trên đúng các tệp ghi trong `tep_ket_qua`
(bản trước khi sửa được chép vào `_sao_luu`). Người bán bất thường: thuộc sheet F0 (tô đỏ) hoặc danh bạ ghi
trạng thái khác đang hoạt động. Bản gửi công ty không ghi lý do chọn, tên danh sách cảnh báo, hay thu nhập nơi khác.
"""
import datetime as dt
import json
import shutil
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.dont_write_bytecode = True
D = Path(__file__).resolve().parent
sys.path[:0] = [str(D), str(D.parents[1] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts")]
import cau_con_sot  # noqa: E402
import phan_tich_bang_luong  # noqa: E402
sys.path.append(str(Path(__file__).resolve().parents[2] / "phan-tich-ho-so-thue" / "scripts"))
import mat_hang_bang_ke as MH  # noqa: E402  (trùng tên hàm trong tệp này)
import quy_tac as Q  # noqa: E402
from kq2_chung import DuLieu  # noqa: E402

VIEN = Side(style="thin", color="A6A6A6")
DO, NEN_DO, DAU = "C00000", "F4CCCC", "1F4E78"
SH_NCC, SH_TN = "NCC_bat_thuong_HoaDon", "TNCN_nhieu_noi"
SH_G_NCC, SH_G_TN = "H_Nguoi_ban_ho_so", "I_Quyet_toan_TNCN"


def o(ws, r, c, v, dam=False, nen=None, mau="000000", dang=None, vien=True, xuong=True):
    x = ws.cell(r, c, v)
    x.font = Font(name="Times New Roman", size=10, bold=dam, color=mau)
    x.alignment = Alignment(wrap_text=xuong, vertical="top")
    if vien:
        x.border = Border(left=VIEN, right=VIEN, top=VIEN, bottom=VIEN)
    if nen:
        x.fill = PatternFill("solid", fgColor=nen)
    if dang:
        x.number_format = dang
    elif isinstance(v, (dt.date, dt.datetime)):
        x.number_format = "dd/mm/yyyy"
    elif isinstance(v, (int, float)):
        x.number_format = "#,##0;-#,##0"
    return x


def bang(ws, r, cot, dong, do=()):
    """Ghi bảng từ dòng r; do: chỉ số dòng tô đỏ. Trả dòng trống kế tiếp."""
    for c, t in enumerate(cot, 1):
        o(ws, r, c, t, True, DAU, "FFFFFF")
    for i, row in enumerate(dong):
        for c, v in enumerate(row, 1):
            o(ws, r + 1 + i, c, v, nen=NEN_DO if i in do else None, mau=DO if i in do else "000000")
    return r + 2 + len(dong)


def sheet(wb, ten, tieu_de, ghi_chu, rong):
    if ten in wb.sheetnames:
        del wb[ten]
    ws = wb.create_sheet(ten)
    for i, w in enumerate(rong, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    o(ws, 1, 1, tieu_de, True, mau=DAU, vien=False, xuong=False)
    o(ws, 2, 1, ghi_chu, vien=False, xuong=False)
    ws.freeze_panes = "A4"
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def mat_hang_bang_ke(d):
    """{(MST, số hóa đơn): [mặt hàng]} từ bảng kê đã chuẩn hóa (cột So_HD, MST_goc, Mat_hang). Không có thì rỗng."""
    ra = {}
    for p in d.h.tep("bang_ke", nhieu=True) or []:
        for _, rows in Q.tv.cac_sheet(p):
            rows = list(rows)
            if not rows or not {"So_HD", "MST_goc", "Mat_hang"} <= {str(x) for x in rows[0]}:
                continue
            c = {str(x): i for i, x in enumerate(rows[0])}
            for r in rows[1:]:
                mh = str(r[c["Mat_hang"]] or "").strip()
                if mh:
                    ds = ra.setdefault((Q.tv.mst(r[c["MST_goc"]]), Q.tv.so_hd(r[c["So_HD"]])), [])
                    if mh not in ds:
                        ds.append(mh)
    return ra


def hoa_don_bat_thuong(d, tam=False):
    """([người bán], [hóa đơn gộp theo (MST, số, ngày)]) - cùng cơ sở hóa đơn mua với quy tắc HD01."""
    f0, db = d.f0 or {}, d.danh_ba
    nhap = d.trang_thai_tam if tam else {}
    ncc, hd, mat_hang = {}, {}, mat_hang_bang_ke(d)
    bk = [x for x in d.bang_ke if x["chieu"] == "MUA"]
    co = {(x["mst"], Q.tv.so_hd(x["so"])) for x in bk}
    for x in bk + [x for x in d.hddt if x["chieu"] == "MUA" and (x["mst"], x["so"]) not in co]:
        m = x["mst"]
        cv = f0.get(m)
        tt = Q.trang_thai(db.get(m)) if db is not None and m else ""
        ngay_doi = Q.ngay_doi(db.get(m)) if db else None
        if m in nhap and not (db and m in db):  # giá trị tạm chỉ bù chỗ danh bạ chưa có
            tt, ngay_doi = nhap[m]["tt"], nhap[m]["ngay"]
            if Q.la_bat_thuong(tt):
                tt += " (tạm)"
        if not cv and not (tt and Q.la_bat_thuong(tt)):
            continue
        s = ncc.setdefault(m, dict(mst=x["mst_hien"], ten=x["ten"], cv=cv or [], tt=tt if tt and Q.la_bat_thuong(tt) else "", ngay_doi=ngay_doi,
                                   f0=bool(cv), gt=0.0, thue=0.0, n=0))
        so_hd = Q.tv.so_hd(x["so"])
        k = (m, so_hd, x["ngay"])
        if k not in hd:
            hd[k] = dict(khoa=m, so=x["so"], ngay=x["ngay"], mst=x["mst_hien"], ten=x["ten"], hang=list(mat_hang.get((m, so_hd), [])), tt=s["tt"], ngay_doi=s["ngay_doi"], gt=0.0, thue=0.0, f0=bool(cv))
            s["n"] += 1
        h = hd[k]
        mh = str(x.get("mat_hang") or x.get("hang") or "").strip()
        if mh and mh not in h["hang"]:
            h["hang"].append(mh)
        for t in ("gt", "thue"):
            h[t] += x[t]
            s[t] += x[t]
    ds = sorted(ncc.values(), key=lambda s: (not s["f0"], -s["gt"]))
    thu_tu = {s["mst"]: i for i, s in enumerate(ds)}
    return ds, sorted(hd.values(), key=lambda h: (thu_tu[h["mst"]], h["ngay"]))


def nguoi_nhieu_noi(d):
    return [(y, x) for y, v in sorted(d.da_nguon.items()) for x in v["nguoi"]]


def noi_bo(wb, d, ncc, hd, nn):
    ten = f"{d.h.ten} - MST {d.h.mst}"
    ws = sheet(wb, SH_NCC, f"HÓA ĐƠN CỦA NGƯỜI BÁN BẤT THƯỜNG - {ten}",
               "Dòng đỏ: người bán thuộc sheet F0 của sổ cảnh báo. Trạng thái người bán là tại lúc tải danh bạ, không phải tại ngày hóa đơn.",
               (16, 46, 14, 14, 50, 18, 16, 18, 44))
    r = bang(ws, 4, ["MST", "Người bán", "Số hóa đơn", "Giá trị chưa thuế", "Công văn cảnh báo", "Trạng thái đăng ký thuế", "Thuế GTGT", "Thuộc F0", "Ngày đổi trạng thái"],
             [[s["mst"], s["ten"], s["n"], round(s["gt"]), "; ".join(s["cv"]), s["tt"], round(s["thue"]), "Có" if s["f0"] else "", s["ngay_doi"]] for s in ncc],
             do={i for i, s in enumerate(ncc) if s["f0"]})
    bang(ws, r + 1, ["MST", "Người bán", "Số hóa đơn", "Ngày", "Mặt hàng", "Giá trị chưa thuế", "Thuế GTGT", "Tổng thanh toán", "Giải trình / ghi chú cán bộ"],
         [[h["mst"], h["ten"], h["so"], h["ngay"], "; ".join(h["hang"])[:200], round(h["gt"]), round(h["thue"]), round(h["gt"] + h["thue"]), None] for h in hd],
         do={i for i, h in enumerate(hd) if h["f0"]})
    ws = sheet(wb, SH_TN, f"NGƯỜI LAO ĐỘNG CÓ THU NHẬP TỪ 2 NƠI TRỞ LÊN - {ten}",
               "Nguồn: tra cứu thu nhập của cơ quan thuế từng năm. Thông tin của bên thứ ba: không đưa vào bản gửi công ty.",
               (7, 28, 14, 16, 18, 18, 8, 70, 18, 18, 52))
    r = bang(ws, 4, ["Năm", "Có thu nhập nơi khác", "Ủy quyền QT thay sai", "Nơi khác lớn hơn công ty", "Còn thuế phải nộp", "TNCT nơi khác"],
             [[str(y), v["tom"]["nhieu_noi"], v["tom"]["uq_sai"], v["tom"]["khac_lon_hon"], v["tom"]["con_pn"], round(v["tom"]["tnct_khac"])]
              for y, v in sorted(d.da_nguon.items())])
    bang(ws, r + 1, ["Năm", "Họ và tên", "MST cá nhân", "Số CCCD", "TNCT tại công ty", "TNCT nơi khác", "Số nơi khác", "Cơ quan chi trả khác (MST, phụ lục)",
                     "Tổng thuế đã khấu trừ", "Thuế còn phải nộp [42]", "Dấu hiệu"],
         [[str(y), x["ten"], x["mst"], x["cccd"], round(x["tnct_nnt"]), round(x["tnct_khac"]), x["so_noi_khac"], x["noi_khac"], round(x["thue_kt"]),
           round(x["con_pn"]), x["dau_hieu"]] for y, x in nn])


def _them_cau(wb, so, nhom, noi_dung, so_tien, cach_hieu, chung_tu, ten_sheet):
    dm = wb["Danh_muc_cau_hoi"]
    cuoi = max(r for r in range(4, dm.max_row + 1) if str(dm.cell(r, 1).value or "").isdigit())
    r = cuoi + 1
    if dm.cell(r, 1).value not in (None, ""):
        dm.insert_rows(r)
    for c, v in enumerate((so, nhom, noi_dung, so_tien, cach_hieu, chung_tu, f"Sheet {ten_sheet}", None, None), 1):
        o(dm, r, c, v)
    dm.cell(r, 7).hyperlink = f"#'{ten_sheet}'!A4"
    dm.row_dimensions[r].height = 60


def _so_cau_ke(wb):
    dm = wb["Danh_muc_cau_hoi"]
    return max(int(dm.cell(r, 1).value) for r in range(4, dm.max_row + 1) if str(dm.cell(r, 1).value or "").isdigit()) + 1


def ban_gui(wb, d, ncc, hd, nn):
    ten = f"{d.h.ten} - Mã số thuế {d.h.mst}"
    them = []
    if hd:
        so = _so_cau_ke(wb)
        cau = (f"Đề nghị cung cấp hồ sơ chứng minh giao dịch mua theo từng hóa đơn của {len(ncc)} người bán ({len(hd)} hóa đơn): "
               "hợp đồng, đơn đặt hàng, giao nhận, vận chuyển, nhập kho, sử dụng, thanh toán. Trong đó có người bán hiện không hoạt động tại địa chỉ, "
               "tạm ngừng hoặc ngừng hoạt động chưa hoàn thành thủ tục theo thông tin đăng ký thuế.")
        ws = sheet(wb, SH_G_NCC, f"CÂU {so}: HỒ SƠ GIAO DỊCH MUA THEO TỪNG HÓA ĐƠN", ten + " - trạng thái đăng ký thuế theo thông tin tại thời điểm lập",
                   (10, 16, 46, 14, 14, 36, 18, 16, 36, 14, 36, 26))
        bang(ws, 4, ["Mã dòng", "MST người bán", "Người bán", "Số hóa đơn", "Ngày", "Mặt hàng", "Chưa thuế", "Thuế GTGT", "Trạng thái đăng ký thuế",
                     "Ngày đổi trạng thái", "Giải trình của công ty", "Chứng từ kèm theo"],
             [[f"{so}.{i}", h["mst"], h["ten"], h["so"], h["ngay"], "; ".join(h["hang"])[:200], round(h["gt"]), round(h["thue"]), h["tt"], h["ngay_doi"], None, None]
              for i, h in enumerate(hd, 1)], do={i for i, h in enumerate(hd) if h["f0"]})
        _them_cau(wb, so, "Thanh toán và người bán", cau, round(sum(h["gt"] for h in hd)), "Chưa gồm thuế GTGT",
                  "Hợp đồng, phiếu giao nhận, vận chuyển, phiếu nhập kho, ủy nhiệm chi, sao kê, đối chiếu công nợ", SH_G_NCC)
        them.append((so, len(hd)))
    uq = [(y, x) for y, x in nn if "Ủy quyền" in x["dau_hieu"]]
    sai = [(y, b) for y, v in sorted(d.da_nguon.items()) for b in v["sai_lech"] if b["loai"] in ("sai_ten", "trung_ma")]
    if uq or sai:
        so = _so_cau_ke(wb)
        cau = ("Đề nghị rà soát quyết toán thuế TNCN: điều kiện nhận ủy quyền quyết toán thay và mã số thuế, số căn cước của các cá nhân ở sheet "
               f"{SH_G_TN}; cung cấp giấy ủy quyền, hợp đồng lao động, bảng lương; kê khai bổ sung nếu sai.")
        ws = sheet(wb, SH_G_TN, f"CÂU {so}: RÀ SOÁT QUYẾT TOÁN THUẾ TNCN", ten, (10, 8, 30, 16, 20, 52, 40, 30))
        ds = [(y, x["ten"], x["mst"], x["tnct_nnt"], "Đang ghi nhận ủy quyền quyết toán thay: xác nhận đủ điều kiện ủy quyền") for y, x in uq]
        ds += [(y, b["ten"], b["mst"], b["tnct"], "Mã số thuế hoặc căn cước chưa khớp thông tin đăng ký: xác nhận lại") for y, b in sai]
        ds.sort(key=lambda a: (a[0], a[1]))
        bang(ws, 4, ["Mã dòng", "Năm", "Họ và tên", "MST cá nhân", "Thu nhập chịu thuế tại công ty", "Nội dung cần xác nhận", "Giải trình của công ty", "Chứng từ kèm theo"],
             [[f"{so}.{i}", str(y), t, m, round(v), n, None, None] for i, (y, t, m, v, n) in enumerate(ds, 1)])
        _them_cau(wb, so, "Lao động, tiền lương và thuế thu nhập cá nhân", cau, round(sum(a[3] for a in ds)), "Thu nhập chịu thuế tại công ty",
                  "Giấy ủy quyền quyết toán, hợp đồng lao động, bảng lương, căn cước công dân", SH_G_TN)
        them.append((so, len(ds)))
    for q in cau_con_sot.tat_ca(d) + phan_tich_bang_luong.cau_hoi(d) + MH.cau_hoi(d, phan_tich_bang_luong.an_giua_ca(d)):
        if q["ten_sheet"] == "J_Bao_hiem_NLD" and any("không có bảo hiểm được trừ" in str(c.value or "")
                                                      for r in wb["Danh_muc_cau_hoi"].iter_rows() for c in r):
            continue  # đã có câu cùng nội dung, cùng danh sách
        so = _so_cau_ke(wb)
        ws = sheet(wb, q["ten_sheet"], f"CÂU {so}: {q['nhom'].upper()}", ten, q["rong"])
        bang(ws, 4, ["Mã dòng"] + q["cot"], [[f"{so}.{i}"] + r for i, r in enumerate(q["dong"], 1)])
        _them_cau(wb, so, q["nhom"], q["noi_dung"], round(q["so_tien"]) if q["so_tien"] is not None else "Xem chi tiết",
                  q["cach_hieu"], q["chung_tu"], q["ten_sheet"])
        them.append((so, len(q["dong"])))
    return them


def main(argv=None):
    cau_hinh = (argv or sys.argv[1:])[0]
    d = DuLieu(cau_hinh)
    ncc, hd = hoa_don_bat_thuong(d)
    nn = nguoi_nhieu_noi(d)
    cfg = json.loads(d.h.path.read_text(encoding="utf-8-sig"))["tep_ket_qua"]
    bk = d.h.kq / "_sao_luu" / f"{dt.datetime.now():%Y%m%d_%H%M%S}"
    bk.mkdir(parents=True)
    for k in ("kq3", "kq3_dau_hieu", "kq3_ban_gui"):
        p = d.h.kq / cfg[k]
        shutil.copy2(p, bk / p.name)
        wb = openpyxl.load_workbook(p)
        if k == "kq3_ban_gui":
            if SH_G_NCC in wb.sheetnames or SH_G_TN in wb.sheetnames:
                raise SystemExit("Bản gửi đã có phần bổ sung này")
            print("bản gửi thêm câu (số câu, số dòng):", ban_gui(wb, d, ncc, hd, nn))
        else:
            noi_bo(wb, d, *hoa_don_bat_thuong(d, tam=True), nn)  # nội bộ có thêm giá trị tạm
        wb.save(p)
    print(f"người bán bất thường {len(ncc)} (F0 {sum(s['f0'] for s in ncc)}) | hóa đơn {len(hd)} (F0 {sum(h['f0'] for h in hd)}) "
          f"| giá trị {round(sum(h['gt'] for h in hd)):,}")
    for y, v in sorted(d.da_nguon.items()):
        print(y, v["tom"])
    for s in ncc:
        print("  ", s["mst"], s["ten"], s["n"], round(s["gt"]), "F0" if s["f0"] else s["tt"])


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
