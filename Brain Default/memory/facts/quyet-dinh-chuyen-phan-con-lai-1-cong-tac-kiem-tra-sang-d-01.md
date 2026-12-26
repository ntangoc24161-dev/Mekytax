---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-25
updated: 2026-12-25
---
Ngày 25/12/2026, user nói **tiếp tục thực hiện**: chép phần còn lại của `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA` sang `D:\01. Cong tac kiem tra`.

- Thư mục `2026` (đã chuyển hôm trước vào `WORK`) được **bỏ qua**.
- Trên G **chưa xóa** gì trong đợt này; cách xử lý nguồn G sau đối chiếu **chưa chốt** (đang hỏi: xóa hết / giữ theo từ khóa / giữ sổ Master...).
- Nhật ký robocopy: `D:\tmp\robocopy_con_lai_2.log`.

**Vì sao:** mở rộng khỏi phạm vi chỉ hồ sơ 2026→WORK, gom thêm MAU, 1- KIEM TRA (2023-2025...), 2- HOA DON, 3- BAO CAO, 4- HANH CHINH, 5- QUY DINH, VAN THU, BIA HSO về ổ D.

**Áp dụng:** đích mặc định phần còn lại là `D:\01. Cong tac kiem tra` (không ghi đè file D mới hơn G nhờ `/XO`); không tự xóa trên G cho đến khi user chốt.
