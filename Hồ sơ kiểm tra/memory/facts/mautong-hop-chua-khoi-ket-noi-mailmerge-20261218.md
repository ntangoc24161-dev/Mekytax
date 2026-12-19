---
type: reference
provenance: assistant
origin: javis-learned
created: 2026-12-18
updated: 2026-12-18
---
Phôi `templates/MAUTONG HOP.docx` (thực tế tính đến 18/12/2026) có thẻ MERGEFIELD nhưng `word/settings.xml` không có khối `<w:mailMerge>` và không có `word/_rels/settings.xml.rels`. File `TONG HOP.docx` Vina và 6 bản sao 09/12-18/12 cùng thiếu kết nối từ lúc trộn đầu. Đã nối lại trên file vụ Vina theo mẫu Phát Hoàng Long (`SELECT * FROM 01_DA_BAN_HANH$`). Chưa nhúng khối này vào phôi (chờ user chốt).

Mâu thuẫn với [[phuong-an-dong-1-an-tren-01-da-ban-hanh-de-merge-truc-tiep]] (13/11/2026 ghi phôi đã liên kết `01_DA_BAN_HANH$`). Cách Dòng 1 ẩn vẫn đúng; chỉ trạng thái file phôi hiện thiếu khối kết nối.

**Áp dụng:** mỗi TONG HOP mới phải kiểm `w:mailMerge` trước khi bảo đã merge; không suy ra phôi đã nối sẵn.
