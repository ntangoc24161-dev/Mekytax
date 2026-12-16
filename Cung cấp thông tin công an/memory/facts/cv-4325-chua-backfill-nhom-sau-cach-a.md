---
type: business
provenance: assistant
origin: javis-learned
created: 2026-12-16
updated: 2026-12-16
---
CV **4325/ANĐT-Đ1** (folder 284, HPG `3604070950` + Lưu Tính `3604107784`) thuộc **KT1/TCS3** nhưng cột N trống.

Giữa tháng 11 cột N còn theo **CBQL từng người**; cả hai DN không có CBQL. Lệnh Bước 2 ngày **19/11** ghi folder 284 thiếu CBQL thì báo thiếu, không in.

Từ **08/12** anh chốt **Cách A**: dòng KT1 ghi `Nhóm 1`…`Nhóm 4`; hồ sơ cũ đã có tên người thì giữ. 4325 lúc đó **cột N trống** (không có tên cũ để giữ) và **không nằm trong các đợt B1 mới** sau 08/12 nên không được backfill.

Skill `in-phan-cong-kt1` **cấm tự gán nhóm lúc in** nếu cột N trống.

**Áp dụng:** Không tự điền nhóm khi in. Chỉ gán khi anh chốt (Javis đã đề xuất Nhóm 2 rồi in cùng 1124; chưa chốt).
