"""Kiểm số dư 152/131/331/511/632 từ IN08, đối chiếu tồn kho IN09, xem tiêu đề IN01-IN04."""
import openpyxl
from collections import defaultdict

OUT = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\ket-qua\THANH_SEN_3603403068"
K11 = OUT + r"\KQ1.1_Kiem_ke_CQT_3603403068_2024-2025_v2.xlsx"
K12 = OUT + r"\KQ1.2_Kiem_ke_ho_so_NNT_3603403068_2024-2025_v2.xlsx"

w2 = openpyxl.load_workbook(K12, read_only=True, data_only=True)
print("--- IN08 dòng cả năm (Nam, TK, PS_No, PS_Co, DuNoDK, DuNoCK, DuCoCK)")
for r in w2["IN08_So_KeToan"].iter_rows(min_row=3, values_only=True):
    if r[1] == 0 and str(r[2]) in ("111", "112", "131", "152", "154", "155", "156", "331", "511", "621", "622", "627", "632"):
        print([r[0], r[2], r[3], r[4], r[5], r[6], r[7]])
agg = defaultdict(lambda: [0, 0, 0, 0])
for r in w2["IN09_Kho_GiaThanh"].iter_rows(min_row=3, values_only=True):
    if r[0] and not str(r[1]).startswith("HĐ "):
        a = agg[r[0]]
        for i, c in enumerate((3, 5, 7, 9)):
            a[i] += r[c] or 0
print("--- IN09 tổng GT (ĐK, Nhập, Xuất, CK):", dict(agg))

w1 = openpyxl.load_workbook(K11, read_only=True, data_only=True)
for wb, names in ((w1, ("IN01", "IN03", "IN04", "IN05")), (w2, ("IN02",))):
    for ws in wb.worksheets:
        if ws.title.split("_")[0] in names:
            rows = list(ws.iter_rows(max_row=5, values_only=True))
            print("==", ws.title, ws.max_row)
            for r in rows:
                print("  ", [str(v)[:22] for v in r if v not in (None, "")])
