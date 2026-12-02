"""Cập nhật KQ1.3 v2 (sheet KQ1_Kiem_ke) sau khi bóc IN08-IN11, IN13 (chỉ sửa KQ1.3 v2 của chính mình)."""
import openpyxl

KQ13 = r"D:\SECOND BRAIN\javis-os\brains\Phân tích hồ sơ thuế\ket-qua\THANH_SEN_3603403068\KQ1.3_Danh_gia_ho_so_3603403068_2024-2025_v2.xlsx"

# dòng: (số dòng thực, số dòng thiếu MST/ký hiệu, mức, lý do, trạng thái chuẩn hóa, việc đã làm)
UPD = {
    17: (1069, None, "Đủ",
         "Sổ cái S03b 2024-2025 bóc đủ, đối chiếu TK 111/112/511/632",
         "Đã chuẩn hóa", "Bóc theo TK và tháng (Thang 0 = cả năm)"),
    18: (1709, None, "Mỏng",
         "Tồn kho 2024-2025 khớp dòng tổng nguồn và TK 152; chi phí HĐ chưa tách 621/622/627",
         "Đã chuẩn hóa", "Bóc tồn kho theo mặt hàng và lũy kế chi phí theo HĐ"),
    19: (733, None, "Đủ",
         "Sổ quỹ TK 1111 đối chiếu khớp sổ cái 1111 cả hai năm",
         "Đã chuẩn hóa", "Bóc phiếu chi (phát sinh Có TK 1111)"),
    20: (913, None, "Đủ",
         "Sổ tiền gửi 3 TK ngân hàng, khớp TK 112; chưa đối sao kê ngân hàng",
         "Đã chuẩn hóa", "Bóc dòng thu và chi"),
    22: (78, 2, "Đủ",
         "TK 511/632 khớp cộng TK con; 1 dòng 511 mỗi năm thiếu MST",
         "Đã chuẩn hóa", "Bóc dòng 511/632, gắn MST và mã hàng từ sổ chi tiết bán hàng"),
}

wb = openpyxl.load_workbook(KQ13)
ws = wb["KQ1_Kiem_ke"]
for r, (so_dong, thieu, muc, ly_do, trang_thai, viec) in UPD.items():
    assert ws[f"B{r}"].value in ("IN08", "IN09", "IN10", "IN11", "IN13"), (r, ws[f"B{r}"].value)
    ws[f"I{r}"] = so_dong
    if thieu is not None:
        ws[f"J{r}"] = thieu
    ws[f"H{r}"] = None
    ws[f"L{r}"] = muc
    ws[f"M{r}"] = ly_do
    ws[f"N{r}"] = trang_thai
    ws[f"O{r}"] = viec
wb.save(KQ13)
print("Đã cập nhật KQ1_Kiem_ke:", ", ".join(ws[f"B{r}"].value for r in UPD))
