---
type: business
provenance: assistant
origin: javis-learned
created: 2026-12-18
updated: 2026-12-18
---
Vụ Công ty TNHH Vina Minh Phát (MST 3602373999), `Bang tinh.xlsx` ngày 18/12/2026:

- Sheet `BANG KE KO HOP LE ` là bảng kê chính thức; sheet `BANG KE KO HOP LE  (2)` chỉ còn khung và khối ký, dữ liệu dòng 12-19 đã xóa. Sao lưu: `Bang tinh.bak-truoc-tro-lai-cong-thuc-20261218.xlsx`.
- 7 công thức đã trỏ sheet chính: `DTCHEP!E305`→`H15` (GTGT 2024), `E314`→`-G15` (chi phí loại 2024), `E335`→`H18` (GTGT 2025), `E344`→`-G18` (chi phí loại 2025); `TINH PHAT + CHAM NOP (C T)!C58`→`H13` (tủ lạnh Q1/2024), `C60`→`H14` (tủ mát Q3/2024), `C66`→`H17` (vivo Y04 Q4/2025).
- Bốn ô còn trỏ sheet `(2)`: `TINH PHAT!C9`, `C11`, `C39`, `C41` (dòng 26, 27, 56, 57 của phôi cũ, đang = 0). Xóa sheet `(2)` sẽ báo `#REF!`.
- Cần mở Excel rồi lưu lại để recalc; đối chiếu tổng bảng kê 21.249.495 và 2.070.505.

**Vì sao:** user đã chốt bảng kê ở sheet chính; công thức phụ của phôi cũ vẫn bám sheet `(2)`.
**Áp dụng:** không xóa sheet `(2)` của Bảng tính vụ này. Thay [[vina-minh-phat-3602373999-bang-ke-cpqlkd-sheet]] (câu sheet `(2)` còn nuôi công thức). Khớp điểm 5 [[vina-minh-phat-3602373999-chot-4-diem-20261218]].
