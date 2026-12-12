"""Kiểm thử bóc danh sách người lao động từ quyết toán TNCN cho IN05 (tờ khai giả, không dùng số thật)."""
import sys
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).parent))
import lap_kq1 as K  # noqa: E402

XML = """<HSoThueDTu xmlns="http://kekhaithue.gdt.gov.vn/TKhaiThue"><HSoKhaiThue>
<CTieuTKhaiChinh><ct16>2</ct16><ct23>300</ct23><ct31>5</ct31><ct35>1</ct35><ct40>7</ct40></CTieuTKhaiChinh>
<PLuc><PLuc_05_1_BK_QTT>
 <BKeCTietCNhan><ct07>Người Một</ct07><ct08>0000000001</ct08><ct09>111</ct09><ct10>1</ct10><ct12>200</ct12><ct17>50</ct17><ct19>10</ct19><ct21>140</ct21><ct22>5</ct22><ct26>7</ct26></BKeCTietCNhan>
 <BKeCTietCNhan><ct07></ct07><ct08></ct08></BKeCTietCNhan>
</PLuc_05_1_BK_QTT><PLuc_05_2_BK_QTT>
 <BKeCTietCNhan><ct07>Người Hai</ct07><ct08>0000000002</ct08><ct09>222</ct09><ct11>100</ct11><ct15>0</ct15></BKeCTietCNhan>
</PLuc_05_2_BK_QTT></PLuc></HSoKhaiThue></HSoThueDTu>"""


class NldTncn(unittest.TestCase):
    def test_boc_hai_phu_luc(self):
        m, ds = K.nld_tncn(ET.fromstring(XML))
        self.assertEqual((m["ct16"], m["ct40"]), ("2", "7"))
        self.assertEqual(len(ds), 2)  # bỏ dòng trống
        a, b = ds
        self.assertEqual((a["Nguon_BK"], a["Ho_ten"], a["MST_CN"], a["CCCD"], a["Tong_TNCT"], a["Thue_da_KT"]), ("05-1", "Người Một", "0000000001", "111", 200.0, 5.0))
        self.assertEqual((a["Tong_giam_tru"], a["TN_tinh_thue"], a["Thue_con_phai_nop"], a["Ghi_chu"]), (60.0, 140.0, 7.0, "Ủy quyền quyết toán thay"))
        self.assertEqual((b["Nguon_BK"], b["Tong_TNCT"], b["Co_trich_10"], b["Co_HDLD"]), ("05-2", 100.0, "Không", "Không"))

    def test_khong_phu_luc(self):
        m, ds = K.nld_tncn(ET.fromstring('<a><CTieuTKhaiChinh><ct16>1</ct16></CTieuTKhaiChinh></a>'))
        self.assertEqual((m["ct16"], ds), ("1", []))

    def test_cong_thuc_chi_dong_nld(self):
        ra = K.cong_thuc_in05([dict(Loai_dong="QTT", Nam=2024), dict(Loai_dong="NLD", Nam=2024), dict(Loai_dong="NLD", Nam=2025)])
        self.assertNotIn("Trung_CCCD", ra[0])
        self.assertEqual(ra[1]["Trung_CCCD"], '=IF(D4="","",IF(COUNTIFS($D$3:$D$5,D4,$B$3:$B$5,B4)>1,"Có","Không"))')
        self.assertTrue(ra[2]["Ty_le_KT_thuc_te"].startswith('=IF(OR(H5=""'))


if __name__ == "__main__":
    unittest.main()
