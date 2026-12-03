---
type: decision
created: 2026-12-02
updated: 2026-12-02
source: chat 2026-12-02 (người dùng yêu cầu chốt phôi mẫu thống nhất)
---
**Phôi mẫu chuẩn** (lưu trong `templates/` của brain Hồ sơ kiểm tra; các lần sau chỉ dùng bản này):

- Tổng hợp hồ sơ kiểm tra: `templates/MAUTONG HOP.docx` (có mail-merge «» đầy đủ).
- Tổng hợp hồ sơ giải thể: `templates/MAUTONG HOP GIAI THE.docx`.
- Đề xuất hoàn giải thể: `templates/MAU DE XUAT HOAN GIAI THE.docx`.
- QĐ khắc phục hậu quả giải thể: `templates/MAU QD KHAC PHUC HAU QUA GIAI THE.docx`.
- Tổng hợp hồ sơ đi: `templates/MAU TONG HOP HO SO DI.docx`.

Mọi tờ trình trong mẫu: có 2 dòng "- Nhất trí với ý kiến đề xuất của bộ phận giải quyết ☐" và "- Ý kiến khác: ...." ngay dưới "Ý kiến phê duyệt"; khối ký Nguyễn Thị Lệ An (từ 01/12/2026).

**Bản trùng cần dọn (chưa xóa, chờ người dùng duyệt):**
- `Kiểm tra giải thể/templates` và `Kiểm tra giải thể/skills|.claude/skills/*/templates`: trùng nội dung với bản Hồ sơ kiểm tra.
- `Hồ sơ kiểm tra/skills|.claude/skills/ho-so-kiem-tra-giai-the/templates/MAUTONG HOP GIAI THE.docx`: đang chứa dữ liệu một doanh nghiệp thật (Sơn Tiền Hải, số QĐ 7092), KHÔNG dùng làm mẫu; cần thay bằng phôi chuẩn.
- `templates/TONG HOP CHUAN DINH DANG.docx`: không có mail-merge, giống MAUTONG HOP ~63%; không dùng làm phôi.
- `templates/MAU QD XPHC GIAI THE.docx`: file hỏng (thiếu [Content_Types].xml), cần dựng lại.

**Vì sao:** cùng một mẫu đang tồn tại ở 3 nơi với nội dung lệch nhau, dễ dùng nhầm bản có dữ liệu cũ.
**Áp dụng:** Khi soạn hồ sơ mới, copy từ phôi chuẩn ở trên; không lấy từ bản skill/copy.

## Cập nhật 2026-12-02
- Đã xóa bản trùng ở `Kiểm tra giải thể/templates` (8 file, trùng nội dung với `Hồ sơ kiểm tra/templates`). Đã đồng bộ các bản trong thư mục skill về đúng phôi chuẩn.
- Đã áp mail merge (MERGEFIELD trùng tên sheet `DuLieuMerge`) cho: QD XPHC giải thể, QD khắc phục hậu quả giải thể, đề xuất hoàn giải thể, tổng hợp hồ sơ đi, MS-03-DCS, cam kết doanh thu-chi phí, đơn xin quyết toán giải thể, và hai tổng hợp MAUTONG HOP / MAUTONG HOP GIAI THE.
- Các trường đã gắn: Ten_NNT, MST, Dia_chi, Giam_doc, Tai_khoan_NH, So_QDKT, Ten_CQT, Ma_CQT.
- `MAU QD XPHC GIAI THE.docx` từng hỏng (thiếu gói docx) và thực chất là QĐ XPHC của vụ Sơn Tiền Hải lưu làm phôi, không phải phôi trống. Đã dựng lại gói docx hợp lệ và gắn trường, nhưng số tiền, căn cứ, thời kỳ vẫn là của vụ cũ, cần thay bằng trường hoặc nhập tay.
- Còn lại chưa gắn trường: nội dung vi phạm, số tiền truy thu, căn cứ pháp lý riêng từng vụ, tên cửa hàng chi nhánh (Vạn Phát Thành). Cần quyết định trường nào lấy từ sheet.
- 2026-12-02: đã xóa `MAU QD XPHC GIAI THE.docx` (QĐ thật của vụ Sơn Tiền Hải, không phải phôi) khỏi templates và các bản skill; bản sao lưu ở scratchpad deleted_xphc. Chưa có phôi QĐ XPHC giải thể chung, chờ người dùng xác nhận.
- 2026-12-02 (người dùng chốt): mail merge trỏ vào sheet 01_DA_BAN_HANH của sổ Danh sach kiem tra quyet toan pro.xlsm (không dùng DuLieuMerge). Dòng ngày tháng năm và số tờ trình của tờ trình, biên bản, văn bản (không phải QĐ) ĐỂ TRỐNG, không gắn trường. Số và ngày của chính QĐ cũng không gắn.
