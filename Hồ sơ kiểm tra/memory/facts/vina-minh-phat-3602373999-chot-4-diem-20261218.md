---
type: decision
created: 2026-12-18
updated: 2026-12-18
source: chat 2026-12-18 (847c0436)
---
Chốt 4 điểm còn treo của hồ sơ Vina Minh Phát (MST 3602373999) ngày 18/12/2026:

1. **Giữ tiền chậm nộp TNDN 810.401 đồng** (sổ ô AR22), không đưa về 0 dù bảng Mục III thể hiện nộp thừa.
2. **Giữ nguyên sheet `QHNS 970` của Bảng tính**, không đồng bộ theo bảng Mục III trên Word. Cột (5) hai sheet đã khớp (2024: 3.762.655; 2025: 1.229.697); cột (3), (4), (6) của QHNS vẫn trống theo chủ ý.
3. **Ngày bắt đầu = ngày công bố** (ô AH22 giữ công thức `=AF22`, ra 17/12/2026). **Ngày báo cáo = ngày ký biên bản + 1**, ô AK22 đổi thành `=AJ22+1`, ra 24/12/2026.
4. **Tên kế toán trưởng là Nguyễn Văn Hòe**, không phải "Hỏe". Đã sửa 9 chỗ gõ cứng trong `TONG HOP.docx`.

**Vì sao:** chủ hồ sơ chốt trực tiếp để khóa bộ hồ sơ về trước ngày ký 23/12/2026.

**Áp dụng:** quy tắc ngày báo cáo = ngày ký BBKT + 1 áp cho các vụ sau khi chưa có ngày riêng; tên kế toán lấy theo sổ `Danh sach kiem tra quyet toan pro.xlsm` cột P. Xem thêm [[vina-minh-phat-3602373999-chot-huong-xu-ly-20261216]].

5. **Bảng kê hóa đơn không hợp lệ đặt ở sheet `BANG KE KO HOP LE ` của `Bang tinh.xlsx`** (sheet chính, không phải bản `(2)`). Tiêu đề đổi thành "(CHI PHÍ QUẢN LÝ KINH DOANH)", dữ liệu ở dòng 12-19, tổng cộng 21.249.495 - 2.070.505. Đã trỏ lại 7 công thức (`DTCHEP!E305`, `E314`, `E335`, `E344` và `TINH PHAT + CHAM NOP (C T)!C58`, `C60`, `C66`) sang sheet này và xóa dữ liệu trùng ở sheet `(2)`.

## Bổ sung 18/12/2026
- Nguyên nhân loại chi phí tài chính: ghi "do Công ty hạch toán chi phí lãi không phục vụ hoạt động sản xuất kinh doanh" (đã sửa 4 đoạn trong TONG HOP.docx: BBXN TV 2024/2025 và BBKT 2024/2025). Đã cập nhật skill `dien-bien-ban-tu-bang-tinh` thành ngoại lệ mặc định cho chi phí tài chính.
- Biên bản công bố QĐKT trong TONG HOP.docx của Vina còn sót chuỗi "ngày …… tháng …… năm 2026" đứng trước trường trộn «Ngay_cong_bo»; đã xóa chuỗi thừa. Phôi `templates/MAUTONG HOP.docx` không có lỗi này.
