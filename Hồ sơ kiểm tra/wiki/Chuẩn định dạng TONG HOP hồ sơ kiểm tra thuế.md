---
type: wiki
status: active
tags: [wiki]
origin: javis-learned
created: 2026-10-08
updated: 2026-11-11
source: [[conversations/2026-10-08]], [[conversations/2026-11-11]]
---
Chuẩn định dạng và bố cục bộ hồ sơ tổng hợp kiểm tra thuế theo kế hoạch chốt từ bản rà soát thực tế [[conversations/2026-10-08]] và hoàn thiện ngày 11/11/2026 [[conversations/2026-11-11]]:
- **Khoảng cách chữ ký trong ô:** Chức danh và họ tên người ký cách nhau mặc định **5 dòng trống** trong cùng 1 ô (Tờ trình, Báo cáo kết quả, Biên bản phân công, Đề nghị pháp lý, Biên bản bàn giao, Quyết định). Trường hợp bị đẩy tràn sang trang mới, tự động giảm xuống **4 dòng** (chuẩn Nghị định 30/2020/NĐ-CP) để gói trọn trong trang in [[conversations/2026-11-11]].
- **Dự thảo Quyết định (chưa ban hành):** Ký hiệu văn bản để khoảng trống dài `Số:              /QĐ-TCS3`, chữ `Số` thẳng dưới chữ `sở` của dòng cơ quan ban hành cấp trên; tuyệt đối không dùng mã tạm `DU_THAO-TRINH-KY`. Dòng địa danh ngày tháng `Trấn Biên, ngày       tháng       năm      ` **để trống toàn bộ cả ngày, tháng và năm** (không giữ năm 2026 cố định), căn giữa ô. Các `Điều 1`, `Điều 2`, `Điều 3`... được in đậm [[conversations/2026-11-11]].
- **Giấy xác nhận giao Quyết định:** Cụm ngày tháng đồng nhất dùng 6 dấu chấm `ngày ...... tháng ...... năm      `, phần năm để trống [[conversations/2026-11-11]].
- **Quy tắc sau ban hành:** Khi QĐKT/QĐGS đã có số và ngày chính thức, các lần xử lý sau **không cập nhật hay ghi đè lại** số và ngày đó; chỉ cập nhật nội dung và số liệu nếu có thay đổi [[conversations/2026-11-11]].
- **Căn cứ Quyết định 1377/QĐ-CT:** Thống nhất ngày ban hành là **30/06/2025** (năm 2025, không dùng 2026) cho toàn bộ phôi và script xuất văn bản [[conversations/2026-11-11]].
- **Quyết định kiểm tra (QĐKT):** Đường gạch ký VML trên chức danh Trưởng thuế cơ sở được căn giữa (khoảng 0 đến 160pt). Điều 1, Điều 2, Điều 3 cùng các dòng chi tiết nội dung kiểm tra được căn đều hai bên và thụt đầu dòng 1,0 cm [[conversations/2026-10-08]].
- **Quyết định giám sát (QĐGS):** Đoạn căn cứ Quyết định kiểm tra trình bày chữ nghiêng cỡ 12; nhãn `Điều 4.` in đậm; toàn bộ căn đều và thụt đầu dòng 1,0 cm [[conversations/2026-10-08]].
- **Biên bản xác nhận số liệu (BBXN):** Tiêu đề mục `I.` và `II.` in đậm căn đều thụt lề 1 cm. Dòng năm kiểm tra và `Đơn vị tính: Đồng` đặt trên cùng một dòng (sử dụng tab right khoảng 8931 twips); thành viên dùng định dạng `+ NĂM 20xx:`, trưởng đoàn dùng `+Năm 20xx`; ĐVT in nghiêng cỡ chữ nhỏ hơn; tuyệt đối không đưa số thuế truy thu hay thu nhập tăng thêm vào BBXN. BBXN Trưởng đoàn chia 2 chỉ tiêu đánh số TT 1 và 2 (QLDN và Bán hàng), không gạch đầu dòng tên chỉ tiêu; có chênh lệch thêm dòng `Giải trình số liệu chênh lệch qua kiểm tra:` rồi xuống dòng `*/`, không chênh lệch ghi `*/ Không chênh lệch` viết thường [[conversations/2026-10-08]], [[conversations/2026-11-11]].
- **Biên bản kiểm tra (BBKT):** Giữ cấu trúc dòng năm và ĐVT cùng một dòng tương tự BBXN. Giữ nguyên khối giải trình có sẵn của phôi, không chèn thêm khối trùng lặp; năm không chênh lệch chỉ ghi `*/ Không chênh lệch.`; giữ đầy đủ mục III và IV [[conversations/2026-10-08]], [[conversations/2026-11-11]].
- **Căn cứ pháp lý loại trừ chi phí tài chính:** Nêu lý do `không tương ứng doanh thu` thay cho cách ghi cũ, kèm căn cứ Thông tư 96/2015/TT-BTC đối với giai đoạn trước 2025 hoặc Điều 10 Nghị định 320/2025/NĐ-CP đối với giai đoạn từ năm 2025 trở đi [[conversations/2026-10-08]].
- **Bảo toàn cấu trúc phôi:** Duy trì 7 khung floating (`tblpPr`), không can thiệp ép giãn dòng `line_spacing=1.15` hàng loạt làm vỡ phôi gốc [[conversations/2026-10-08]].


## Mâu thuẫn
- Quan điểm mới ([[conversations/2026-12-18]]): Khi loại chi phí tài chính (lãi vay, lãi chậm trả), câu giải trình ghi "do Công ty hạch toán chi phí lãi không phục vụ hoạt động sản xuất kinh doanh", không dùng "không tương ứng với doanh thu" (thực tế tính đến 18/12/2026, chốt trên vụ Vina Minh Phát) [[conversations/2026-12-18]].

Lương và khấu hao vẫn dùng "không tương ứng với doanh thu"; hóa đơn có thuế GTGT dùng "không phục vụ hoạt động sản xuất kinh doanh" (cần xác minh khi áp vụ khác) [[conversations/2026-12-18]].
- Cần xác minh (append _open-questions).
