---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-10
updated: 2026-12-10
source: chat 2026-12-10 (6df5794b)
---
Ngày 10/12/2026 user yêu cầu **sửa Bảng tính và tạo hồ sơ đi** cho Công ty TNHH Thanh Thanh Phương (MST 3600840461). Lúc ghi nhớ này chưa có xác nhận đã thực hiện xong, cần kiểm file trước khi báo.

Các lỗi Javis đã báo khi đọc `0. BIEN BAN\Bang tinh.xlsx` (thực tế tính đến 10/12/2026, kiểm lại trên file):
- `KQKDSXKD`: tiêu đề `AA11:AF11` lệch 1 năm (thiếu 2020, lặp 2025), ô `AB20` mất công thức, chưa có dòng tỷ lệ ngang, `AJ12:AJ32` lỗi `#REF!`.
- Bảng tóm tắt tỷ lệ chi phí `AA45:AF58`: công thức thiếu hoặc trỏ nhầm năm, nhầm dòng.
- `CDKT` và `CĐKT `: khối Dọc - Ngang `Q:U` là số tĩnh còn sót từ công ty cũ, không có công thức.

Trên sổ JAVIS PRO (`01_DA_BAN_HANH` dòng 24) còn trống `Thoi_han_KT` và các mốc ngày công bố, bắt đầu, kết thúc, ký BBKT, báo cáo.

**Áp dụng:** khi lập Bang tinh vụ khác, rà khối Dọc - Ngang xem có lỗi tương tự không (chưa xác minh lỗi có nằm ở phôi mẫu). Liên quan [[ho-so-kiem-tra-mst-3600840461-chuyen-da-ban-hanh]].
