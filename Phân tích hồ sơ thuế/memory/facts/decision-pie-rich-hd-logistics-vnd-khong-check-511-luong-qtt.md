---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-28
updated: 2026-12-28
---
Ngày 28/12/2026, sau bản v5 Pie Rich, user chốt:

1. **Hai hóa đơn logistics 4549 và 4935 là VND** (bị ghi nhãn USD) → khai `hoa_don_vnd_ghi_usd` trong `cau_hinh_ho_so.json`, giữ dấu vết.
2. **Sổ 511 đúng, không check HĐĐT** với 511.
3. **Lương lấy theo tờ khai quyết toán thuế TNCN hàng năm** (không có bảng lương tháng).

**Vì sao:** Mua vào 2022 phình ~324 tỷ do quy đổi USD sai; user xác nhận số liệu thực là VND. 511 đã khớp thủ công nên không cần tiếp tục đối chiếu HĐĐT. Không có bảng lương tháng nên nguồn lương là QTT TNCN.

**Áp dụng:** Giữ cấu hình `hoa_don_vnd_ghi_usd` cho đúng 2 HĐ; không dùng lệch 511-HĐĐT làm phát hiện trên hồ sơ này; phần lương đối chiếu Có 334 với thu nhập chịu thuế trên QTT TNCN theo năm.
