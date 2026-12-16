---
type: preference
created: 2026-12-15
updated: 2026-12-15
source: chat 2026-12-15 (6df5794b)
---
Vụ Thanh Thanh Phương MST 3600840461, user chốt 15/12/2026 cách viết BBXN/BBKT:

**Vì sao:** bản điền lần trước thiếu tiêu đề giải trình, gộp QLDN với bán hàng, câu loại lương/KH và hóa đơn chưa thống nhất; tối cùng ngày user chốt mẫu `gồm:` hai dòng `+` và bắt buộc có thuế GTGT đầu vào tương ứng khi DS LOAI CP có số.

**Áp dụng:**
- Năm có chênh: dòng `Giải trình số liệu chênh lệch qua kiểm tra:` rồi mới `*/`.
- QLDN hai nhóm: `*/ Chi phí quản lý doanh nghiệp giảm X đồng, gồm:` rồi `+` lương+KH (`không tương ứng với doanh thu`) rồi `+` phần còn lại (`không phục vụ hoạt động sản xuất kinh doanh` + `Chi tiết Phụ lục 0N đính kèm` đúng năm). Năm chỉ một nhóm thì không dùng `gồm:`.
- Có thuế GTGT đầu vào > 0: thêm `*/ Thuế GTGT đầu vào được khấu trừ giảm tương ứng là ...` ngay dưới nhóm hóa đơn (trước 01/07/2025: khoản 10 Điều 1 TT 26/2015). GTGT = 0 thì không ghi dòng 0, không gắn GTGT năm khác.
- Tách `*/ Chi phí bán hàng` và `*/ Chi phí tài chính`, mỗi ý một hàng. CPTC 2025 (171đ TK 6358) ghi `cộng sai số học`.
- Bảng số liệu cỡ chữ 11; số âm viết trong ngoặc đơn.
- BBKT chép nguyên văn khối giải trình BBXN; năm có chuyển lỗ thì thêm dòng Chuyển lỗ ngay dưới Thu nhập chịu thuế.
- Thuế TNDN truy thu = 0 thì không kê dòng đó.
- Không thêm bảng chi tiết lương vào biên bản (giữ bảng 2022/2023 đã có, không chèn 2021).
- Phụ lục hóa đơn 8 cột, tách theo năm: PL01 năm 2022 (HĐ 0013467, ngày 10/01/2021, GTGT 1.363.636); PL02 năm 2023 (4 HĐ TGDĐ, GTGT 1.479.272). Đặt sau đoạn kết BBKT.
