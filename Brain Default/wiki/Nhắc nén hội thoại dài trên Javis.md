---
type: wiki
status: active
tags: [wiki]
origin: javis-learned
created: 2026-12-28
updated: 2026-12-28
source: [[conversations/2026-12-28]]
---
Người dùng yêu cầu: khi cuộc hội thoại vượt khoảng 20 tin thì kiểm tra mức token và nhắc để chuyển tiếp sang cuộc hội thoại mới, nhưng vẫn thao tác trên bộ ngữ cảnh cũ. [[conversations/2026-12-28]]

Đã chốt làm trên web: lời nhắc hiện khi phiên có từ 20 tin trở lên; nút "Nén hội thoại" chạy lệnh `/compact`; nút "Để sau" ẩn nhắc trong tab đó. (thực tế tính đến 28/12/2026) [[conversations/2026-12-28]]

Hướng bàn giao bằng file `wiki/_session-handoff.md` (mở chat mới đọc handoff) từng được đề xuất là lựa chọn chính; bản đã giao tạm dùng `/compact` trong cùng chat để tránh hai cơ chế song song. (cần xác minh nếu vẫn muốn mở chat mới thật) [[conversations/2026-12-28]]

Lỗi đã ghi nhận: sau khi nén, lời nhắc có thể hiện lại vì số tin vẫn ≥20; hướng sửa là chỉ nhắc lại sau khi có thêm 20 tin kể từ lần nén gần nhất. (mục tiêu) [[conversations/2026-12-28]]
