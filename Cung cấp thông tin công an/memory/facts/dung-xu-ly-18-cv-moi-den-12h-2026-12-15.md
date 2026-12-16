---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-15
updated: 2026-12-15
---
Ngày 15/12/2026 (~09:25), anh lệnh **Dừng chạy 18 file mới đến 12h** sau khi script thử lúc thiết lập chế độ tiết kiệm token đã kích việc `r_688d8b66c0`.

**Đã làm:** huỷ/gỡ reminder `r_688d8b66c0` (Xử lý 18 CV MOI mới); hoàn lại danh sách "đã thấy" của script về trạng thái trước lúc thử, để cron `r_1cc2d1abeb` lúc **12:00** vẫn nhận 18 file là mới và kích xử lý.

**Hiện trạng sau lệnh:** chỉ còn lịch quét tiết kiệm token 12:00 mỗi ngày (`r_1cc2d1abeb`).

**Vì sao:** không xử lý sớm ngoài khung 12h đã chốt.

**Áp dụng:** không kích lại xử lý 18 file trước 12:00; để cron 12h nhận là mới. Fact quét `quet-cv-moi-12h-2026-12-15` vẫn giữ phân loại; trạng thái việc sớm đã huỷ theo lệnh này.
