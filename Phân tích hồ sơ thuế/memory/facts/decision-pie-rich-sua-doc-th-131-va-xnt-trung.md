---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-28
updated: 2026-12-28
---
Ngày 28/12/2026, sau lần chạy lỗi vì bộ đọc không nhận layout công nợ TH (STT | Đối tượng / Mã ĐT) và sheet XNT tiêu đề 進耗存, user trả lời **"ok sửa đi"**.

**Vì sao:** Số liệu có sẵn và khớp năm trước-sau; lỗi ở cách đọc. TH-131-USD giữ riêng không cộng VND. XNT mới có 2021–2023.

**Áp dụng:** Sửa `kiem-tra-cong-ho-so/scripts/thu_vien.py` (đã có regression test); chạy lại KQ; `ton_kho_lau` (skill `phan-tich-xnt-kho`) vẫn chưa đọc 進耗存 trừ khi user duyệt thêm.
