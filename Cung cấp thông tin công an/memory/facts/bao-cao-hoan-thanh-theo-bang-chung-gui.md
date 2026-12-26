---
type: preference
provenance: user
origin: javis-learned
created: 2026-12-26
updated: 2026-12-26
---
Người dùng chấp thuận các biện pháp sau sau lỗi lần chạy 12:16: có nhật ký gửi bot (gui-log.jsonl) ghi thời gian và kết quả; chỉ báo 'đã gửi' khi có dòng ok: true; cập nhật trạng thái trong gói ngay lúc gửi; kiểm chứng bước xem trước theo bằng chứng chứ không theo lời khai của báo cáo. (Nguồn: [[conversations/2026-12-26]])

**Vì sao:** Lần trước báo cáo ghi 'không gửi lại' trong khi trạng thái vẫn là 'chưa gửi', khiến không kiểm chứng được.

**Áp dụng:** Mọi báo cáo gửi/chuyển/ghi sổ phải dẫn được bằng chứng (dòng log, ảnh kiểm sổ). Không có bằng chứng thì nói rõ là chưa làm.
