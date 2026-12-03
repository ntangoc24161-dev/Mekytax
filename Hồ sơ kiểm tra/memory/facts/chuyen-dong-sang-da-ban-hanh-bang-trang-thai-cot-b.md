---
type: preference
provenance: user
origin: javis-learned
created: 2026-12-02
updated: 2026-12-02
---
Người dùng yêu cầu: khi phân tích xong và cần ban hành, phải chuyển được dòng công ty sang sheet đã ban hành nhanh, thay cho copy-paste dòng.

Theo báo cáo của Javis ngày 02/12/2026 (chưa thấy người dùng xác nhận đã chạy thử):
- Đã gắn macro `JavisStatusMove` vào `Danh sach kiem tra quyet toan pro.xlsm`.
- Cách dùng: bật Enable Content, ở `02_DANG_THUC_HIEN` chọn cột B = `1. Đã ban hành`, dòng chuyển sang `01_DA_BAN_HANH` kèm công thức và các cột `DocSo`.

**Vì sao:** thao tác tay chậm và dễ mất công thức.

**Áp dụng:** sau mỗi lần ghi sổ, kiểm tra macro còn trong file. Liên quan [[chuyen-sheet-01-da-ban-hanh-khi-tao-ho-so-di]].
