"""Ghi bảng kết quả kiểm lại 10 phát hiện (file mới, không sửa KQ3)."""
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import build_gd1 as b

DST = b.OUT / "KQ3_Kiem_lai_10_phat_hien_3603403068_2024-2025.xlsx"
assert not DST.exists()
head = ["STT", "Quy tắc", "Nội dung", "KQ3 v3 ghi", "Kết quả kiểm từ file gốc", "Số sau kiểm", "Kết luận kiểm", "Việc cần làm"]
data = [
    [1, "GT07", "Mua vào chỉ có trên bảng kê, không có trên HĐĐT", 1886245712,
     "38 dòng (735 triệu) vẫn có trên HĐĐT, chỉ ghi khác số HĐ hoặc MST. Còn 2 dòng 492,8 triệu cùng tiền khác ngày và 2 dòng 2,1 triệu không tìm thấy", 494907040, "SAI phần lớn",
     "Đối chiếu tay HĐ 3955 (25/11/2025) trên bảng kê với HĐ 3935 (24/11/2025) trên HĐĐT, cùng 491.879.677"],
    [2, "DQ07", "HĐ hủy, thay thế vẫn nằm trên bảng kê", 744187513,
     "12 dòng đều trỏ tới hóa đơn mã 2, 3, 5 (thay thế, điều chỉnh, đã bị điều chỉnh), còn hiệu lực. Không dòng nào trỏ tới mã 4 hoặc 6", 0, "SAI - bỏ phát hiện",
     "Sửa quy tắc trạng thái: chỉ loại mã 4 và 6"],
    [3, "GT04", "Giá trị mua vào: tờ khai [23] so HĐĐT", 994281053,
     "Tính đúng mã trạng thái thì tổng trị tuyệt đối chênh theo quý còn 500,6 triệu; lớn nhất Q4/2025 là 214,1 triệu", 500641881, "ĐÚNG nhưng thổi số",
     "Rà hóa đơn Q4/2025, trong đó có HĐ 491,9 triệu ở dòng 1"],
    [4, "HD01", "Mua từ NCC thuộc F0 hoặc danh sách công an", 1870970257,
     "5 nhà cung cấp đúng. Giá trị HĐĐT còn hiệu lực là 1.833,2 triệu", 1833220257, "ĐÚNG, chỉnh số", "Đọc công văn công an; kiểm lại dòng F0 của PJICO trong sổ"],
    [5, "HD03", "Tỷ trọng mua từ NCC rủi ro", "5,14%", "Tính lại 5,22% (theo bảng kê 5,28%), vẫn trên ngưỡng 5% nhưng sát ngưỡng", "5,22%", "ĐÚNG, sát ngưỡng", "Phụ thuộc việc xác nhận TM Grow"],
    [6, "DT02", "Doanh thu 511 không ghép được giá vốn", 11890628525,
     "Phần lớn do mã hợp đồng ghi khác. Ghép các cặp gần giống: 24/2024 DT 9.134,7 / GV 8.067,3; 04/2025 DT 1.707,3 / GV 1.697,4; HD12 DT 780,9 / GV 812,2 (triệu). Còn lại khoảng 180 triệu chưa có giá vốn", 180065741,
     "THỔI SỐ - cần cán bộ xác nhận mã", "Yêu cầu bảng đối chiếu mã hợp đồng. Nếu HD12 đúng là một thì hợp đồng này lỗ 31,3 triệu"],
    [7, "TT01", "Cụm hóa đơn cùng ngày cùng NCC đạt ngưỡng", 15333885758,
     "Số cộng đúng (68 cụm). Chỉ 8 cụm (198,4 triệu) mà từng hóa đơn đều dưới ngưỡng, đúng nghĩa chia nhỏ", 198350838, "ĐÚNG số, dễ hiểu nhầm",
     "Yêu cầu chứng từ chuyển khoản cho cả 68 cụm; ưu tiên 8 cụm chia nhỏ"],
    [8, "TN18", "Chi tiền mặt mua hàng đạt ngưỡng", 845690478, "Đúng 20 phiếu; 17 phiếu tìm được hóa đơn điện tử cùng số tiền", 845690478, "ĐÚNG - vững nhất",
     "Rà khấu trừ thuế GTGT và chi phí của 20 phiếu"],
    [9, "LD03", "Người trên 05-2 không khấu trừ 10%", 1775827763, "XML đúng 21 người, thấp nhất 49,5 triệu; không có số thuế khấu trừ", 1775827763,
     "ĐÚNG, còn phụ thuộc cam kết", "Yêu cầu cam kết 02/CK-TNCN"],
    [10, "TN05", "Tồn kho và dở dang so doanh thu", 13269845828, "BCTC đúng: 2024 147,15%; 2025 62,71% (bản cơ quan thuế 47,91%). Đều trên 30%", 13269845828,
     "ĐÚNG", "Kiểm kê dở dang theo hợp đồng"],
]
other = [
    ["GT01", "Doanh thu HĐĐT so tờ khai", "Q2/2025 lệch 87.739.000", "Hết chênh khi tính HĐ thay thế số 12, 13. SAI - bỏ phát hiện"],
    ["TN02", "Doanh thu TNDN so HĐĐT", "2025 lệch 87.739.000", "SAI - cùng nguyên nhân"],
    ["GT03", "Thuế đầu ra", "Q3/2024 và Q2/2025", "Chỉ còn Q3/2024: HĐĐT thấp hơn tờ khai 15.188.600"],
    ["GT05", "Thuế đầu vào HĐĐT so [24]", "theo cách tính cũ", "Tổng trị tuyệt đối còn 13.648.770"],
    ["GT08", "HĐĐT không có trên bảng kê", "166 dòng", "131 hóa đơn, 1.036.557.437 theo cách tính đúng"],
    ["HD04", "Top 5 nhà cung cấp", "65,70%", "65,31%, vẫn vượt 50%"],
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Kiem_lai"
thin = Side(style="thin", color="808080")
bd = Border(left=thin, right=thin, top=thin, bottom=thin)


def put(r, c, v, bold=False, color="000000", fill=None):
    x = ws.cell(r, c, v)
    x.font = Font(name="Times New Roman", size=10, bold=bold, color=color)
    x.alignment = Alignment(wrap_text=True, vertical="top")
    x.border = bd
    if fill:
        x.fill = PatternFill("solid", fgColor=fill)
    if isinstance(v, int) and v > 1000:
        x.number_format = "#,##0"
    return x


ws["A1"] = "KIỂM LẠI 10 PHÁT HIỆN ĐIỂM CAO TỪ FILE GỐC - MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN (3603403068)"
ws["A1"].font = Font(name="Times New Roman", size=13, bold=True, color="1F4E78")
ws["A2"] = "Lỗi hệ thống phát hiện khi kiểm: các bước trước chỉ tính hóa đơn trạng thái mới, loại cả mã 2, 3, 5 còn hiệu lực. KQ1.1, KQ2.1, KQ3 v3 chưa được sửa."
ws["A2"].font = Font(name="Times New Roman", size=10, italic=True, color="C00000")
for c, h in enumerate(head, 1):
    put(4, c, h, True, "FFFFFF", "1F4E78")
for i, row in enumerate(data, 5):
    for c, v in enumerate(row, 1):
        put(i, c, v)
    verdict = row[6]
    fill = "F8CBAD" if verdict.startswith(("SAI", "THỔI")) else "E2EFDA" if verdict == "ĐÚNG" or "vững" in verdict else "FFE699"
    ws.cell(i, 7).fill = PatternFill("solid", fgColor=fill)
r = 5 + len(data) + 1
ws.cell(r, 1, "Quy tắc khác bị ảnh hưởng bởi cùng lỗi trạng thái hóa đơn").font = Font(name="Times New Roman", size=11, bold=True, color="1F4E78")
for c, h in enumerate(["Quy tắc", "Nội dung", "KQ3 v3 ghi", "Sau kiểm"], 1):
    put(r + 1, c, h, True, "FFFFFF", "1F4E78")
for i, row in enumerate(other, r + 2):
    for c, v in enumerate(row, 1):
        put(i, c, v)
for col, w in zip("ABCDEFGH", (8, 40, 38, 26, 70, 17, 22, 48)):
    ws.column_dimensions[col].width = w
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(DST)
print(DST.name)
