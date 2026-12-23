---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-22
updated: 2026-12-22
---
- **Lần mời = 2** nếu DN đã có trong `DANH SACH BAN HANH TB MOI CCTT` **hoặc** đã có thông báo trong file `2. TB 03 06 CO THANH LAP CONG TY DANG HOAT DONG.docx` (quy tắc B / OR).
- **Phạm vi:** lấy chuẩn 441, **lọc bỏ** DN đã đổi sang trạng thái hoàn thành thủ tục chấm dứt / tương đương; ghi phần loại vào **Phần 2** danh sách.
- **NĐD / CCCD / SĐT:** chỉ lấy từ danh bạ; thiếu thì để trống (không bóc từ TB cũ làm nguồn chính sau khi user chốt).
- **Phôi:** TT03 làm sạch từ `2-TB CUNG CAP HO SO QUYET TOAN (2).docx`; TT06 bóc trang đầu file TB 03 06.
- **Logic giữ mời:** TT03 “ngừng HĐ nhưng chưa hoàn thành thủ tục” **vẫn mời**; chỉ loại khi đã hoàn thành thủ tục/giải thể hoặc user chỉ định loại.

**Vì sao:** User chốt `1b`, lọc DN đổi trạng thái ghi Phần 2, lấy từ danh bạ còn không thì trống.
**Áp dụng:** Khi dựng/cập nhật `DS_MailMerge_TB_Moi_GiaiTrinh_TT03_06_Ngoc90_*.xlsx` và 2 phôi Word.
