---
type: wiki
status: active
tags: [wiki]
origin: javis-learned
created: 2026-11-27
updated: 2026-11-27
source: [[conversations/2026-11-27]]
---
Trong quá trình số hóa và trích xuất hồ sơ văn bản hành chính thuế, số và ký hiệu công văn đến/đi thường bị ghi chép hoặc điền thêm bằng tay, khiến các mô hình OCR thông thường không nhận diện được hoặc nhận diện sai lệch [[conversations/2026-11-27]].

Quy trình xử lý chuẩn hóa bao gồm các bước từ chi phí thấp đến cao [[conversations/2026-11-27]]:
1. Đối chiếu tên tệp nếu tệp scan đã được đặt tên theo quy chuẩn có kèm số hiệu và ngày ban hành [[conversations/2026-11-27]].
2. Render crop riêng vùng tiêu đề văn bản (góc trên bên phải) thành hình ảnh để đọc trực quan (human-in-the-loop hoặc mô hình thị giác) thay vì dựa vào OCR văn bản in [[conversations/2026-11-27]].
3. Tìm kiếm chéo với dữ liệu sẵn có trong sổ theo dõi theo cặp khóa phụ gồm MST và khoảng thời gian ban hành [[conversations/2026-11-27]].
4. Trong trường hợp vẫn chưa xác định được chính xác, tạm ghi cờ 'CHƯA XÁC ĐỊNH - ghi tay' và sử dụng khóa chống trùng tạm thời (Tên tệp + MST + Ngày) thay cho khóa chuẩn (Số CV + MST) để tránh ghi đè dữ liệu sai lệch (thực tế tính đến 27/11/2026) [[conversations/2026-11-27]].
