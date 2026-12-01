"""Sheet 7: canh cột bảng cuối, bỏ chiều cao dòng cố định, ghi chú các HĐĐT không có giá chưa thuế."""
import openpyxl
from openpyxl.styles import Alignment, Font
import build_kq22 as k
import build_kq3 as b3
import kq3_data as K

GT = k.OUT / "KQ3_NNT_Giai_trinh_Chi_tiet_3603403068_2024-2025_v7.xlsx"
dd = K.collect()
total = {}
for x in dd["inv"]["MUA"]:
    if not float(x["GT_chua_thue"] or 0) and float(x.get("Tong_TT") or 0):
        total[(str(x["So_HD"]), x["Ngay_HD"].date())] = float(x["Tong_TT"])
g = openpyxl.load_workbook(GT)
w = g["7_Lech_HDDT_BangKe"]
head = next(r for r in range(1, w.max_row + 1) if w.cell(r, 2).value == "Ngày HĐ (HĐĐT)")
w.cell(head, 9, "Ghi chú")
w.cell(head, 9)._style = w.cell(head, 8)._style
r, flagged, equal = head + 1, 0, 0
while w.cell(r, 4).value:
    d_ = w.cell(r, 2).value
    key = (str(w.cell(r, 1).value), d_.date() if hasattr(d_, "date") else d_)
    note = None
    if key in total and not w.cell(r, 6).value:
        flagged += 1
        same = abs(total[key] - w.cell(r, 7).value) < 1
        equal += same
        note = (f"HĐĐT không có giá chưa thuế, tổng thanh toán {total[key]:,.0f}".replace(",", ".")
                + (" - khớp bảng kê" if same else " - khác bảng kê"))
    w.cell(r, 9, note)
    w.cell(r, 9)._style = w.cell(r, 5)._style
    r += 1
start = next(i for i in range(r, w.max_row + 1) if w.cell(i, 1).value == "Dòng mua vào chỉ có trên bảng kê")
w.delete_rows(start + 1, w.max_row)
rows = [[None if str(x["So_HD"]) in ("None", "") else x["So_HD"], None, x["Ngay_HD"], x["MST_chuan"], x["Ten_DoiTac"],
         K.f(x["GT_chua_thue"]), K.f(x["Thue_GTGT"]), None] for x in dd["only_bk"]]
b3.table(w, start + 1, ["Số HĐ", "Ngày HĐ (HĐĐT)", "Ngày HĐ (bảng kê)", "MST", "Tên", "Giá trị (bảng kê)", "Thuế (bảng kê)", ""],
         rows, money=(6, 7))
w.column_dimensions["E"].width = 62
w.column_dimensions["I"].width = 58
for row in w.iter_rows(min_row=head):
    w.row_dimensions[row[0].row].height = None
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top", horizontal=c.alignment.horizontal)
        if hasattr(c.value, "year"):
            c.number_format = "dd/mm/yyyy"
g.save(GT)
print("HDDT khong co gia chua thue trong bang lech:", flagged, "| tong thanh toan khop bang ke:", equal)

g = openpyxl.load_workbook(GT)
w = g["7_Lech_HDDT_BangKe"]
for row in w.iter_rows():
    a_, note_ = row[0], w.cell(row[0].row, 9)
    if str(a_.value or "").startswith(("HĐ cùng số", "Dòng mua vào")):
        a_.alignment = Alignment(wrap_text=False, vertical="top")
    if isinstance(note_.value, str) and note_.value.startswith("HĐĐT không có"):
        note_.value = note_.value.replace("chưa thuế. tổng", "chưa thuế, tổng")
    elif str(a_.value) == "829" and w.cell(a_.row, 6).value == 0:
        note_.value = "File HĐĐT ghi giá trị 0, cần xem hóa đơn gốc"
    elif str(a_.value) == "515" and w.cell(a_.row, 4).value == "3002166133":
        note_.value = "HĐĐT là hóa đơn bán hàng, lấy tổng thanh toán làm giá trị; bảng kê thấp hơn"
g.save(GT)
