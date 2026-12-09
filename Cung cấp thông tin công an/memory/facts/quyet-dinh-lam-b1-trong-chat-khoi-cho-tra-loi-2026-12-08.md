---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-08
updated: 2026-12-08
---
**Quyết định 08/12/2026:** khi worker nhánh A `t_f23d2262bf38` kẹt nhãn CHỜ TRẢ LỜI (báo sai chỉ thấy Drive baggy dù account `cungcapthongtin-mac-dinh` đã ACTIVE), chủ lệnh **làm B1 thẳng trong chat** để khỏi vòng đó.

**Vì sao:** Nhãn CHỜ TRẢ LỜI là cổng hệ thống sau khi máy tự kiểm B1 fail, không phải câu hỏi nghiệp vụ cần chủ gõ đáp án.

**Áp dụng:** Đợt 5 CV 07/12 (1124, 677, 2552, C46028, 13047) làm B1 trên chat với account `cungcapthongtin-mac-dinh`; hủy/không dựa worker Kanban đang kẹt. Không mặc định mọi B1 sau đều bỏ workflow trừ khi chủ nói lại.
