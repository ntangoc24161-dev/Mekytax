---
superseded_by: nhanh-a-b1-chay-lai-17h-2026-12-08
type: business
provenance: source
origin: javis-learned
created: 2026-12-08
updated: 2026-12-08
---
Nhánh A việc `t_f23d2262bf38` (`wf:quản-lý-công-văn-công-an`) xử lý 5 CV Công an mới trong Drive CV MOI (`folderId` `1CANEGTj5KR3M5biQBS_8YAr5lV4d70c6`): **1124/CQĐT-CSKT-Đ2**, **677/PC03-Đ3**, **2552/CAP-PCTP**, **C46028/CSKT-Đ7**, **13047/CSKT-Đ3**.

- **Thực tế tính đến ~12:25 08/12/2026:** B1 chưa qua kiểm chứng sau các lượt 07/12 và lượt chạy lại 08/12. Chưa ghi dòng `NHAP_HO_SO`, chưa `UPLOAD_UPDATE`, chưa tạo 5 folder STT, chưa MOVE PDF, chưa cập nhật cột B; chưa sang B2.
- Local đã có `md/B1-boc-tach-2026-12-07.md` và `md/B1-so-rows-2026-12-07.json`: **40 dòng** (1+4+6+2+27 DN), **17 KT1 có CBQL**, **23 [CHƯA XÁC ĐỊNH]**.
- Nguyên nhân lượt 08/12: `cungcapthongtin-mac-dinh` và `ralph-urbane` đang `initializing`; đọc metadata sổ sống trả "No account found". Chỉ `baggy-mesail` ACTIVE (chủ cấm dùng).
- Hạn (tính đến 08/12): CV 1124, 677, C46028 đã quá hạn; CV 2552 và 13047 hạn 10/12/2026.

**Áp dụng:** Không chuyển B2 khi Cổng 1 chưa đạt. Chủ kết nối lại Drive đến ACTIVE rồi mới chạy đủ checklist B1. Không lặp vòng khi Drive còn initializing.


## Lịch sử
- [2026-12-08] Bị thay thế bởi [[nhanh-a-b1-chay-lai-17h-2026-12-08]] (user đổi thông tin).
