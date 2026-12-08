---
type: preference
provenance: user
origin: javis-learned
created: 2026-12-06
updated: 2026-12-06
---
Khi ghi danh sách loại vào Bang tinh, người dùng yêu cầu:
1. Hóa đơn: cột STT, số HĐ, ngày, tên công ty, MST người bán, mặt hàng, tiền hàng, thuế GTGT, ghi chú; chia theo năm rồi theo quý.
2. Tách 2 sheet theo loại chi phí: một sheet chi phí bán hàng, một sheet chi phí QLDN.
3. Lương: MST/CCCD, họ tên, số tiền theo từng năm, ghi vào sheet `LOẠI LƯƠNG`, không đưa vào bảng kê hóa đơn.
4. Sheet tính phạt lấy thuế GTGT tương ứng từng quý từ bảng kê hóa đơn loại; sheet DTCHEP nhận tổng chi phí và thuế đầu vào bị loại.

**Vì sao:** tách đúng loại chi phí để đối chiếu DTCHEP và tính phạt theo quý, tránh trộn lương với hóa đơn.

**Áp dụng:** dọn dữ liệu hồ sơ khác trên sheet bảng kê cũ trước khi ghi; sao lưu Bang tinh trước khi sửa; lương chọn từ tờ khai 05-1 hoặc KQ2_TNCN_LD2 theo ngưỡng tổng loại người dùng đặt.
