---
type: preference
provenance: user
origin: javis-learned
created: 2026-12-14
updated: 2026-12-14
---
- User chốt công thức cột **số kiểm tra** thuế TNDN phải nộp: `=ROUND(IF(thu nhập tính thuế<0;0;thu nhập tính thuế*thuế suất);0)` (áp mọi năm trên DTCHEP).
- Số miễn giảm năm **2020, 2021:** `=ROUND(thuế TNDN*30%;0)`.
- Với Phúc Nguyên Tiến, sau đó user giữ miễn giảm 2021 chỉ ở cột báo cáo; cột kiểm tra để 0 (xem decision riêng).
- **Vì sao:** thống nhất cách làm tròn và điều kiện âm của thu nhập tính thuế trên phôi Bang tinh.
- **Áp dụng:** khi sửa/điền DTCHEP các hồ sơ khác, dùng cùng công thức trừ khi user chỉ định khác.
