---
type: wiki
status: active
tags: [wiki]
origin: javis-learned
created: 2026-12-26
updated: 2026-12-26
source: [[conversations/2026-12-26]]
---
Khi ổ làm việc cục bộ và Drive File Stream không mirror tự động, sau mỗi lần tạo hoặc sửa file trong `0. BIEN BAN` phải đồng bộ sang đúng thư mục vụ trên Drive (thực tế tính đến 26/12/2026). [[conversations/2026-12-26]]

Quy trình bắt buộc: (1) tạo đủ nhánh thư mục đích nếu chưa có; (2) chép vào đúng `...\0. BIEN BAN\` của vụ; (3) đối chiếu dung lượng bản nguồn và bản đích trước khi báo xong; (4) không để file hồ sơ (ví dụ `TONG HOP.docx`) nằm ở gốc thư mục công tác kiểm tra. [[conversations/2026-12-26]]

Javis tự thực hiện bước đồng bộ này sau mỗi lần ghi, không hỏi lại user (mục tiêu vận hành). [[conversations/2026-12-26]]


## Mâu thuẫn
- Quan điểm mới ([[conversations/2026-12-26]]): Khi đồng bộ hồ sơ kiểm tra từ ổ làm việc cục bộ lên Google Drive File Stream, không dùng ánh xạ tự động sang nhánh `Other computers\My Laptop` (thực tế tính đến 26/12/2026). [[conversations/2026-12-26]]

Bản làm việc chính giữ trên ổ cục bộ; chỉ chép lên Drive khi được yêu cầu rõ (thực tế tính đến 26/12/2026). [[conversations/2026-12-26]]

Bản Drive dễ thấy ưu tiên nhánh `My Drive` (ví dụ `G:\My Drive\01. Cong tac kiem tra\...`), vì nhánh Other computers có thể offline/streaming và không hiện tr
- Cần xác minh (append _open-questions).
