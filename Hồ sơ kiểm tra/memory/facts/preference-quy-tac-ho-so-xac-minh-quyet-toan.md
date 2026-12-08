---
type: preference
provenance: user
origin: javis-learned
created: 2026-12-07
updated: 2026-12-08
source: chat 2026-12-08 (5001691f)
---
Người dùng chốt 07-08/12/2026, áp dụng mọi vụ sau, không hỏi lại.

**Khi nào:** mặc định chạy ngay sau hồ sơ về; chỉ bỏ khi user nói không lập.

**Lọc NCC & thống nhất 3 văn bản:** nguồn `Tong_hop_HDDT_BangKe`; loại NNT đang hoạt động, ngừng đã hoàn thành thủ tục và **bỏ mọi công ty có giá trị mua vào chưa thuế = 0** trên bảng kê công ty cung cấp. Giữ ngừng chưa xong thủ tục / tạm ngừng / không hoạt động tại địa chỉ / chờ xác minh tại địa chỉ (khi giá trị mua vào chưa thuế > 0). Chi nhánh lấy trạng thái công ty mẹ. Số tiền cộng theo bảng kê mua vào, không lấy KQ2.1/KQ3. **Số lượng công ty trên Biên bản làm việc = Công văn xác minh = Tờ trình xác minh (khớp 1-1)**: các công ty do chính Thuế cơ sở 3 quản lý **vẫn đưa vào yêu cầu xác minh trong Công văn** (phối hợp nội bộ qua `Nơi nhận: Tổ QLDN 1,2`, phần `Kính gửi` ghi các CQT ngoài địa bàn). Khi liệt kê nhóm bị loại ghi đúng lý do trạng thái, không ghi "không có trong danh bạ". NCC không MST hoặc MST gốc không có trong danh bạ thì hỏi user.

**Thể thức:** BBLV không có nhóm hóa đơn Công ty đã thống nhất loại khỏi chi phí. Công văn NCC: cột Tình trạng hoạt động của MST, không cột số tiền. Ngày ban hành CV bỏ trống năm. Ký hiệu `Số: /TCS3-KTr1` canh dưới chữ CƠ. Hai tờ trình có ô check Wingdings ở dòng Nhất trí với ý kiến đề xuất. Người ký mặc định Nguyễn Thị Lệ An. Căn cứ quy trình: QĐ 1161/QĐ-CT ngày 14/08/2026; Luật QLT 108/2025/QH15; không dùng QĐ 970 và Luật 38.

**Cam kết + gộp:** bắt buộc có công văn cam kết doanh thu, chi phí, người lao động ở cuối bộ; chuyển toàn bộ vào cuối `TONG HOP.docx` rồi bỏ file `Ho so xac minh.docx` riêng; dọn `*backup*`/`*.bak*` ra thư mục tạm, chỉ giữ file chính trong `0. BIEN BAN`.

**Vì sao:** user yêu cầu ghi nhớ để lần sau áp dụng luôn.
**Áp dụng:** skill `xac-minh-ho-so-quyet-toan` bước 1-9.
