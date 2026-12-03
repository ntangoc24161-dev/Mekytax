---
type: reference
provenance: assistant
origin: javis-learned
created: 2026-12-02
updated: 2026-12-02
---
Thực tế trong phiên 02/12/2026 (Javis tự phát hiện và báo đã sửa), khi nạp dữ liệu từ DB NNT vào sổ:
- Ngày cấp ĐKKD bị lệch một ngày do múi giờ khi ghi qua Excel COM.
- CCCD mất số 0 đầu.

**Áp dụng:** sau khi nạp, đọc lại và đối chiếu cột ngày với nguồn cho mọi dòng; ghi CCCD và MST dạng văn bản.
