---
type: decision
provenance: user
origin: javis-learned
created: 2026-11-08
updated: 2026-12-15
---
Người dùng chốt chế độ quét CV MOI hàng ngày lúc **12:00** theo hướng **tiết kiệm token**:

- Cron sống: `r_1cc2d1abeb` (mode `script`, file `Javis/scripts/quet-cv-moi.py`).
- Thư mục trống hoặc không có file mới → in `[SILENT]` và dừng, không gọi LLM.
- Có file mới → script tự tạo việc mode=`task` để phân loại + chạy workflow (nhánh A/B).
- Cron AI cũ `r_7c63a0c056` đã huỷ ngày 15/12/2026 (đốt token cả khi không có CV mới).
- Loop `ho-so-cung-cap-cong-an` vẫn `enabled: false`, chỉ giữ mô tả quy trình.

## Lịch sử
- [2026-11-08] Reminder AI `r_7c63a0c056` 12:00 hàng ngày, mức full.
- [2026-11-20] Ghi chú superseded_by phan-quyen-quet-ho-so-ca-tu-dong-tren-vps.
- [2026-12-15] Đổi sang cửa kiểm script + kích task khi có mới để tiết kiệm token.
