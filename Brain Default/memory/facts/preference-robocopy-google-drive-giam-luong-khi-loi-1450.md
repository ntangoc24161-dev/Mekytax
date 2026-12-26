---
type: preference
provenance: assistant
origin: javis-learned
created: 2026-12-25
updated: 2026-12-25
---
Ngày 25/12/2026, lần robocopy 8 luồng từ Google Drive (`G:\`) sang `D:\01. Cong tac kiem tra` bị hỏng giữa chừng với lỗi Windows **1450** (thiếu tài nguyên hệ thống); một số file lẻ không chép được (ví dụ `DB NNT.xls`, `DT.xlsx`, `So theo doi danh sach Thong bao moi.xlsx`, `TO TRINH 2026.doc`).

**Áp dụng:** khi chép hàng loạt từ ổ sync Google Drive trên máy này, ưu tiên **ít luồng (khoảng 2)** thay vì nhiều luồng song song để tránh 1450.
