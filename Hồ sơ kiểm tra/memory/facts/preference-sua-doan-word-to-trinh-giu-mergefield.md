---
type: preference
provenance: assistant
origin: javis-learned
created: 2026-12-22
updated: 2026-12-22
---
**Preference (thực tế phát sinh 22/12/2026 khi sửa tờ trình XPHC Vina Minh Phát):** khi cập nhật tờ trình trong file `TONG HOP` đã nối Mail Merge, không ghi đè từng run làm mất trường trộn.

**Vì sao:** lần sửa đầu mất **6** MERGEFIELD ở 2 đoạn; chỉ phát hiện khi đối chiếu số trường trước/sau.

**Áp dụng:** chép nguyên đoạn từ phôi `MAUTONG HOP.docx`, rồi ghi lại giá trị thật / giữ trường trộn (`Tong_phat_sinh`...); đối chiếu số MERGEFIELD trước khi chốt. Đã ghi vào `skills/ho-so-kiem-tra-ke-hoach/SKILL.md`.
