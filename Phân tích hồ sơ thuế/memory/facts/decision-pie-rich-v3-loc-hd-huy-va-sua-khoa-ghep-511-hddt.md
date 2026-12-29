---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-28
updated: 2026-12-28
source: chat 2026-12-28 (daa1e528)
---
Ngày 28/12/2026, sau Lệnh 3 Pie Rich, user trả lời **"làm cả 2"** cho hai việc đề xuất:

1. Lọc HĐ hủy và HĐ thay thế (sửa `_sheet_rows`), rồi chạy lại Lệnh 1-3 thành **v3**.
2. Sửa khóa ghép 511-HĐĐT trong `kq2_them.py`: bỏ ghép số chứng từ NKC với số hóa đơn; **ghép theo ngày và số tiền** (đã quy đổi USD, đã loại HĐ hủy).

**Vì sao:** Báo cáo KQ2 "khớp HĐ 0" là lỗi khóa code; đối chiếu thủ công gần tuyệt đối. HĐ hủy làm phình bán ra 2022 và làm lệch GT01/TN02 trên KQ3.

**Áp dụng:** Ưu tiên cả hai trước khi giao bản gửi NNT; mở KQ3 Excel tính lại công thức và đọc mắt bản gửi.
