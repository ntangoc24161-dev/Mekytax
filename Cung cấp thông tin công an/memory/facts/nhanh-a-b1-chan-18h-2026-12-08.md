---
superseded_by: nhanh-a-b1-xong-trong-chat-2026-12-08
type: business
provenance: source
origin: javis-learned
created: 2026-12-08
updated: 2026-12-08
---
Nhánh A việc `t_f23d2262bf38` (`wf:quản-lý-công-văn-công-an`) xử lý 5 CV trong Drive CV MOI (`folderId` `1CANEGTj5KR3M5biQBS_8YAr5lV4d70c6`): **1124, 677, 2552, C46028, 13047**.

- **Quyết định chủ ~17:27 08/12:** chạy lại B1 ghi `NHAP_HO_SO`, tạo 5 folder STT, MOVE PDF, `UPLOAD_UPDATE`.
- **Thực tế tính đến ~17:46-18:07 08/12:** lần chạy quy trình lúc 17:46 **lỗi**. Kiểm chứng Cổng 1 **không đạt** sau các lượt 07/12 và chạy lại 08/12: chưa ghi 40 dòng `NHAP_HO_SO`, chưa `UPLOAD_UPDATE`, chưa tạo 5 folder STT, chưa MOVE/COPY PDF, chưa cập nhật cột B; chưa sang B2.
- Worker list Composio googledrive lúc kiểm: chỉ `googledrive_baggy-mesail` ACTIVE (chủ cấm dùng), **không** có `cungcapthongtin-mac-dinh` / `ralph-urbane`.
- Local sẵn `md/B1-boc-tach-2026-12-07.md` + `md/B1-so-rows-2026-12-07.json`: **40 dòng** (1+4+6+2+27 DN); **17 KT1 có CBQL**; **23 [CHƯA XÁC ĐỊNH]** là thiếu cơ quan thuế/Tổ KT, chỉ **1 dòng thiếu MST** (CV 1124).
- Hạn (tính đến 08/12): 1124, 677, C46028 đã quá hạn; 2552 và 13047 hạn 10/12/2026.

**Áp dụng:** Không sang B2 khi Cổng 1 chưa đạt. Không lặp vòng khi worker chưa list thấy Drive cungcapthongtin ACTIVE. Sau B1, xem trước bot CA vẫn chờ chủ chốt trước khi in/Zalo.


## Lịch sử
- [2026-12-08] Bị thay thế bởi [[nhanh-a-b1-xong-trong-chat-2026-12-08]] (user đổi thông tin).
