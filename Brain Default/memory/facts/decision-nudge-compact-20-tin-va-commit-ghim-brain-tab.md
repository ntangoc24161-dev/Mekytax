---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-28
updated: 2026-12-28
source: chat 2026-12-28 (1925a08b)
---
Ngày 28/12/2026: sau khi bàn các hướng (`/compact`, `_session-handoff`, memory, skill mới), người dùng chốt "ok em làm đi". Javis đã triển khai lời nhắc khi phiên ≥20 tin (tin user + trợ lý), nút "Nén hội thoại" gọi `/compact`, nút "Để sau" ẩn trong tab; ngưỡng theo số tin (chưa theo token). (thực tế tính đến 28/12/2026)

Người dùng tiếp tục chốt "có làm đi" cho việc sửa lỗi lời nhắc hiện lại sau khi nén (cần mốc đếm sau lần nén) và commit lên nhánh `ghim-brain-tab`.

**Lệch so với ý ban đầu (cần xác minh nếu làm tiếp):** yêu cầu gốc nghiêng về mở chat mới kèm bàn giao; bản giao đã làm dùng `/compact` trong cùng chat thay cho mở chat mới + `wiki/_session-handoff.md`.

**Vì sao:** Tiết kiệm token khi chat dài; chấp nhận làm tính năng nhắc trên web trước.

**Áp dụng:** Giữ ngưỡng nhắc ~20 tin; hoàn tất sửa không nhắc lại ngay sau nén; commit theo nhánh đã nêu.
