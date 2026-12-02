"""Chạy: python -m unittest test_kiem_doc (dữ liệu giả)."""
import json
import tempfile
import unittest
from pathlib import Path

import openpyxl

import kiem_doc as k


def dung(tam, mst_to_khai="0101010101", bang_ke_ten="Vatvao"):
    goc = Path(tam)
    (goc / "tk.xml").write_text(f"<r><mst>{mst_to_khai}</mst></r>", encoding="utf-8")
    wb = openpyxl.Workbook()
    wb.active.title = bang_ke_ten
    ws = wb.create_sheet("Bangke")
    for r in (["Số", "Ngày", "Tên", "Mst", "Tên vt", "Tiền", "Thuế"], ["1", "02/01/2024", "A", "0202020202", "x", 100, 10]):
        ws.append(r)
    wb.save(goc / "bk.xlsx")
    cfg = goc / "cau_hinh_ho_so.json"
    cfg.write_text(json.dumps(dict(mst="0101010101", ten="CÔNG TY GIẢ", ky=[2024], thu_muc_ho_so=str(goc),
                                   nguon=dict(to_khai_xml="tk.xml", bang_ke="bk.xlsx", so_mua="khong_co.xlsx"))), encoding="utf-8")
    return k.Kiem(k.N.HoSo(cfg)).chay()


def muc(rows, nguon):
    return [r[2] for r in rows if r[0] == nguon]


class KiemDoc(unittest.TestCase):
    def test_sai_ho_so_thi_dung_ngay(self):
        with tempfile.TemporaryDirectory() as t:
            rows = dung(t, mst_to_khai="0999999999")
        self.assertEqual([(r[0], r[2]) for r in rows], [("Đúng hồ sơ", k.LOI)])

    def test_phan_biet_dat_thieu_loi(self):
        with tempfile.TemporaryDirectory() as t:
            rows = dung(t)
        self.assertEqual(muc(rows, "Bảng kê mua vào"), [k.DAT])
        self.assertEqual(muc(rows, "Bảng kê bán ra"), [k.LOI])  # có tệp nhưng không có sheet bán ra
        self.assertEqual(muc(rows, "Sổ chi tiết mua hàng"), [k.THIEU])
        self.assertEqual(muc(rows, "Nhật ký chung"), [k.THIEU])


if __name__ == "__main__":
    unittest.main()
