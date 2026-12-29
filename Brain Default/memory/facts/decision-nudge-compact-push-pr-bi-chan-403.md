---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-28
updated: 2026-12-28
---
Sau khi Javis báo đã sửa lời nhắc nén (đếm tin từ lần nén gần nhất qua mốc `compact_at_msg`) và commit nhánh `ghim-brain-tab`, người dùng trả lời «có» (hiểu là đồng ý xử lý phạm vi còn lại và đẩy PR).

Push chưa thực hiện được vì tài khoản máy không có quyền ghi `blogminhquy/javis-os`. Người dùng hỏi «vì sao phải đẩy lên GitHub»; Javis giải thích: backup, đưa vào bản chạy trên VPS/máy khác, và quy ước PR/CI/Release. User chưa chốt «không đẩy».

Về màn Nhóm và Hội thoại: Javis kết luận hai màn không dùng phiên chat có `/compact` nên không gắn nhắc nén trong PR này (lý do ghi trong commit).

**Vì sao:** Hoàn tất đưa tính năng nhắc nén vào bản chính thức qua quy trình repo.

**Áp dụng:** Giữ commit local; khi có quyền ghi thì push nhánh, mở PR tiếng Anh, chờ CI rồi merge `main`.
