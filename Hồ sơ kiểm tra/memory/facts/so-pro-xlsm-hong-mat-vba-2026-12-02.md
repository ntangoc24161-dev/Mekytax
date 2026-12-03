---
type: business
provenance: assistant
origin: javis-learned
created: 2026-12-02
updated: 2026-12-02
---
Thực tế tính đến 02/12/2026 (Javis kiểm tra trực tiếp trong phiên):

- `Danh sach kiem tra quyet toan pro.xlsm` tại `00. Theo doi chung` không mở được bằng Excel (báo định dạng hoặc đuôi file không hợp lệ).
- Metadata ghi `creator=openpyxl`, sửa lúc 16:10 ngày 02/12/2026. File thiếu `xl/vbaProject.bin`, content type là xlsx dù đuôi `.xlsm`. Python vẫn đọc được dữ liệu sheet.
- File khóa `~$...` từ 25/11 là khóa treo, không phải lỗi chính.
- Bản còn macro: `Danh sach kiem tra quyet toan pro_bak.xlsm` (24/11, mở được, dữ liệu chỉ đến 24/11) và bản `.bak-truoc-sua-vba-docso-20261113-091026.xlsm` (13/11).
- Đang chờ người dùng chọn: khôi phục từ `_bak.xlsm`, hoặc ghép dữ liệu sheet hiện tại với macro của bản bak. Chưa sửa file nào theo hội thoại này.

**Vì sao cần nhớ:** khôi phục nguyên bản 24/11 có thể mất dữ liệu nhập sau đó.

**Áp dụng:** trước khi ghi vào sổ này, kiểm tra file đã được khôi phục chưa. Không lưu `.xlsm` bằng cách làm mất VBA (với openpyxl phải giữ VBA, `keep_vba=True`), và kiểm tra file sau khi ghi. Trạng thái này hết hiệu lực khi sổ đã khôi phục xong.
