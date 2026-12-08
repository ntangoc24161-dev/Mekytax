---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-06
updated: 2026-12-06
---
Ngày 06/12/2026 người dùng chọn phương án **2 skill**, không gộp thành 1 skill.

- `phan-loai-hop-thu-van-thu`: dọn hộp thư `VAN THU` (lọc MD5, OCR phân loại, chuyển 7 nhánh đích).
- `luu-so-van-ban-quy-dinh`: lưu và vào sổ văn bản quy định, dùng độc lập hoặc nối tiếp.

**Vì sao:** phần vào sổ quy định cần chạy được cả khi nhận file lẻ ngoài hộp thư.
**Áp dụng:** lệnh "dọn hộp thư Văn thư" gọi skill phân loại; lệnh "vào sổ quy định" gọi skill sổ.
