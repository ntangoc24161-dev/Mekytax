"""Kiểm thử da_nguon.py bằng số giả (không dùng dữ liệu công ty thật)."""
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
import da_nguon as DN  # noqa: E402

NNT = "0100000001"
H = ["MST cá nhân", "Tên cá nhân", "Nguồn dữ liệu", "MST CQ chi trả", "Tên MST CQ chi trả", "Cá nhân uỷ quyền quyết toán thay",
     "Tổng Thu nhập chịu thuế", "Tổng số tiền  giảm trừ gia cảnh", "Số thuế còn PN [42]", "Số CCCD"]


def dong(mst, ten, ct, tn, uq="", nguon="Bảng kê 05-1/BK-QTT-TNCN", con=0, cccd=""):
    return [mst, ten, nguon, ct, "Đơn vị " + ct, uq, tn, 11, con, cccd]


class DocTraCuu(unittest.TestCase):
    def test_doc_va_chuan_hoa(self):
        ds = DN.doc_tra_cuu([H, dong("8000000001", "Nguyễn A", NNT, 100, "X", cccd="001"), [None] * 10])
        self.assertEqual(len(ds), 1)
        x = ds[0]
        self.assertEqual((x["mst"], x["mst_ct"], x["tnct"], x["uq"], x["nguon"], x["cccd"]), ("8000000001", NNT, 100.0, True, "05-1", "001"))

    def test_thieu_cot(self):
        with self.assertRaises(ValueError):
            DN.doc_tra_cuu([["Tên cá nhân"], ["A"]])


class PhanTich(unittest.TestCase):
    def setUp(self):
        self.tc = DN.doc_tra_cuu([H,
                                  dong("8000000001", "Nguyễn Văn A", NNT, 30, "X", cccd="001"),
                                  dong("8000000001", "Nguyễn Văn A", "0200000002", 90, con=5, cccd="001"),
                                  dong("8000000002", "Trần Thị B", NNT, 50, cccd="002"),
                                  dong("8000000003", "Lê Văn C", NNT, 40, cccd="003")])

    def test_nhieu_noi(self):
        kq = DN.phan_tich(self.tc, [], NNT)
        self.assertEqual(len(kq["nguoi"]), 1)
        x = kq["nguoi"][0]
        self.assertEqual((x["tnct_nnt"], x["tnct_khac"], x["con_pn"], x["uq"]), (30.0, 90.0, 5.0, True))
        self.assertIn("Ủy quyền", x["dau_hieu"])
        self.assertIn("lớn hơn", x["dau_hieu"])
        self.assertEqual((kq["tom"]["uq_sai"], kq["tom"]["con_pn"], kq["tom"]["so_tra_cuu"]), (1, 1, 3))

    def test_doi_bang_ke(self):
        bk = [dict(ten="Nguyen Van A.", mst="8000000001", cccd="", tnct=30, uq=True, bk="05-1"),   # khớp (bỏ dấu, dấu chấm)
              dict(ten="Phạm Văn X", mst="002", cccd="", tnct=50, uq=False, bk="05-1"),            # CCCD của Trần Thị B
              dict(ten="Lê Văn C", mst="999", cccd="", tnct=40, uq=False, bk="05-1"),              # khớp tên, sai mã
              dict(ten="Hồ Văn D", mst="777", cccd="", tnct=10, uq=False, bk="05-1"),              # một mã hai người
              dict(ten="Hồ Văn E", mst="777", cccd="", tnct=10, uq=False, bk="05-1"),
              dict(ten="Đỗ Văn F", mst="", cccd="", tnct=5, uq=False, bk="05-2")]                  # không thấy
        loai = {x["ten"]: x["loai"] for x in DN.phan_tich(self.tc, bk, NNT)["sai_lech"]}
        self.assertEqual(loai, {"Phạm Văn X": "sai_ten", "Lê Văn C": "sai_ma", "Hồ Văn D": "trung_ma", "Hồ Văn E": "trung_ma", "Đỗ Văn F": "khong_thay"})

    def test_ten_khop(self):
        self.assertEqual(DN.ten_khop("K'Việt", "KViệt"), "khop")
        self.assertEqual(DN.ten_khop("Danh Nhân", "Danh Lữ Nhân"), "gan")
        self.assertEqual(DN.ten_khop("Đặng Ngọc Tú", "Hồ Mạnh Giao"), "")


class MauCuTest(unittest.TestCase):
    def test_doc_mau_tra_cuu_cu(self):
        r = DN.doc_tra_cuu([
            ["MST cá nhân", "Tên cá nhân", "Nguồn dữ liệu", "Thu nhập chịu thuế TNCN", "Thuế TNCN",
             "MST cơ quan chi trả", "Tên cơ quan chi trả", "Ủy quyền quyết toán", "Số thuế còn phải nộp"],
            ["8", "A", "Bảng kê 05-2/BK-QTT-TNCN", "100", "10", "99", "B", "X", "5"]])[0]
        self.assertEqual((r["tnct"], r["thue_kt"], r["mst_ct"], r["uq"], r["con_pn"]), (100, 10, "99", True, 0))


if __name__ == "__main__":
    unittest.main()
