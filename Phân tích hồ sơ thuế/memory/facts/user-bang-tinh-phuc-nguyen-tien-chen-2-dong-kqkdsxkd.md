---
superseded_by: decision-pnt-dtchep-chuyen-lo-dong-27-khong-them-dieu-chinh-
type: business
provenance: assistant
origin: javis-learned
created: 2026-12-09
updated: 2026-12-09
---
- File: `Bang_tinh_3603698904_2020-2025_v1.xlsx` trong thư mục `0. BIEN BAN`. Bản đã chèn là bản thật.
- Sheet KQKDSXKD: dòng 27 = "Chuyển lỗ được chuyển kỳ này (ctC3)", dòng 29 = "Thuế TNDN được miễn, giảm trong kỳ (ctC12)". Cả hai đang trống ở mọi năm 2020-2025 vì chưa có số liệu.
- Đã kiểm tra: công thức dòng 34 `=N26+N32-N33` và dòng 35 `=IFERROR(N28/N34,"")` đúng vị trí mới. 56 tham chiếu từ các sheet khác sang KQKDSXKD đều dịch đúng, không có `#REF!`. Vùng in là `$A$1:$AG$66`.
- Các bản nháp `D:\tmp_insert\work.xlsx` và `D:\tmp_bangtinh_backup_before_insert.xlsx` là bản CHƯA chèn (65 dòng, công thức cũ). KHÔNG copy đè lên file trong `0. BIEN BAN`, vì sẽ mất hai dòng mới.
- Chưa xác nhận được giá trị đã tính lại trong Excel; cần người dùng mở file kiểm số.
- Việc chờ người dùng chốt: điền dòng 29 năm 2020 = 17.988.033 (ctC12 của tờ khai bổ sung 2020). Dòng 27 (ctC3) năm 2020 = 0.


## Lịch sử
- [2026-12-14] Bị thay thế bởi [[decision-pnt-dtchep-chuyen-lo-dong-27-khong-them-dieu-chinh-]] (user đổi thông tin).
