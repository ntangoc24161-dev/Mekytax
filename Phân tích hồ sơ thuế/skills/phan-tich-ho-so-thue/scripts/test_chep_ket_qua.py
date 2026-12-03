import json
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import chep_ket_qua as C  # noqa: E402


class TestChep(unittest.TestCase):
    def setUp(self):
        d = Path(tempfile.mkdtemp())
        self.kq, self.goc = d / "kq", d / "goc"
        self.giao = self.goc / "4. KET QUA PHAN TICH"
        self.kq.mkdir()
        self.giao.mkdir(parents=True)
        self.cfg = self.kq / "cau_hinh_ho_so.json"
        self.cfg.write_text(json.dumps(dict(thu_muc_ho_so=str(self.goc))), encoding="utf-8")
        (self.kq / "KQ2.1_A_v1.xlsx").write_bytes(b"mot")
        (self.kq / "KQ2.1_A_v2.xlsx").write_bytes(b"hai")
        (self.kq / "KQ3_Gui_NNT_A.xlsx").write_bytes(b"gui")
        cu = self.giao / "KQ2.1_A_v1.xlsx"
        cu.write_bytes(b"mot")
        t = time.time() - 3600
        os.utime(cu, (t, t))
        (self.giao / "Gui_NNT_A.xlsx").write_bytes(b"gui")  # cán bộ đã bỏ tiền tố KQ3_
        os.utime(self.giao / "Gui_NNT_A.xlsx", (t, t))

    def test_xem_truoc_khong_ghi(self):
        _, bao = C.lam(self.cfg)
        self.assertTrue(any(r[0] == "CHÉP" and r[1] == "KQ2.1_A_v2.xlsx" for r in bao))
        self.assertFalse((self.giao / "KQ2.1_A_v2.xlsx").exists())

    def test_ghi_va_sao_luu(self):
        C.lam(self.cfg, ghi=True, don_brain=True, hom_nay="20260101")
        self.assertEqual((self.giao / "KQ2.1_A_v2.xlsx").read_bytes(), b"hai")
        sl = self.giao / "sao-luu/ket-qua-cu_20260101"
        self.assertTrue((sl / "KQ2.1_A_v1.xlsx").exists())
        self.assertTrue((sl / "Gui_NNT_A.xlsx").exists())
        self.assertTrue((sl / "NHAT_KY_CHUYEN.csv").exists())
        self.assertTrue((self.kq / "sao-luu/ban-cu_20260101/KQ2.1_A_v1.xlsx").exists())
        _, bao = C.lam(self.cfg, ghi=True, hom_nay="20260101")
        self.assertTrue(all(r[0] == "ĐÃ CÓ" for r in bao))

    def test_ban_o_ho_so_moi_hon_thi_bo_qua(self):
        p = self.giao / "KQ2.1_A_v1.xlsx"
        p.write_bytes(b"can bo sua")
        t = time.time() + 3600
        os.utime(p, (t, t))
        _, bao = C.lam(self.cfg, ghi=True)
        self.assertTrue(any(r[0] == "BỎ QUA" and r[1] == "KQ2.1_A_v2.xlsx" for r in bao))
        self.assertEqual(p.read_bytes(), b"can bo sua")

    def test_dang_mo_thi_bo_qua(self):
        (self.giao / "~$2.1_A_v1.xlsx").write_bytes(b"")
        _, bao = C.lam(self.cfg, ghi=True)
        self.assertTrue(any(r[0] == "BỎ QUA" for r in bao))
        self.assertTrue((self.giao / "KQ2.1_A_v1.xlsx").exists())


if __name__ == "__main__":
    unittest.main()
