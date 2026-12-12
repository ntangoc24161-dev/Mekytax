import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts"))
import danh_ba as DB  # noqa: E402

chuan = lambda v: str(v).strip()


def ghi(p, dong):
    wb = openpyxl.Workbook()
    for r in dong:
        wb.active.append(r)
    p.parent.mkdir(parents=True, exist_ok=True)
    wb.save(p)


class DanhBaTest(unittest.TestCase):
    def setUp(self):
        self.tam = tempfile.TemporaryDirectory()
        self.goc = Path(self.tam.name)
        self.d = self.goc / "3. DU LIEU BO SUNG" / "3.2. Danh ba"

    def tearDown(self):
        self.tam.cleanup()

    def test_gop_nhieu_tep_tep_moi_thang(self):
        dau = ["Mã số thuế", "Trạng thái"]
        ghi(self.d / "Danh ba NNT 2026-01-01.xlsx", [dau, ["1", "cũ"], ["2", "chỉ ở tệp cũ"]])
        ghi(self.d / "danhba nnt 2026-05-01.xlsx", [dau, ["1", "mới"], ["3", "bổ sung"]])
        ghi(self.d / "Danh_sach_doi_tac.xlsx", [dau, ["9", "không phải danh bạ"]])
        ra, nk = DB.doc(self.goc, None, chuan)
        self.assertEqual({k: v["Trạng thái"] for k, v in ra.items()}, {"1": "mới", "2": "chỉ ở tệp cũ", "3": "bổ sung"})
        self.assertEqual(len(nk), 2)

    def test_phieu_tam_chi_lay_dong_da_dien(self):
        ghi(self.d / DB.TEN_TAM.format(mst="X"), [["tiêu đề"], ["MST", "Trạng thái tạm", "Ngày đổi trạng thái", "Nguồn, ngày tra"],
                                                  ["1", "NNT tạm ngừng KD có thời hạn", dt.date(2026, 1, 1), "web"], ["2", None, None, None]])
        ra = DB.doc_tam(self.goc, "X", chuan)
        self.assertEqual(list(ra), ["1"])
        self.assertEqual(ra["1"]["nguon"], "web")


if __name__ == "__main__":
    unittest.main()
