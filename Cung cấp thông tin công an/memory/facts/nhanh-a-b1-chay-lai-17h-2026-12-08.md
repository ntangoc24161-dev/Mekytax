---
superseded_by: nhanh-a-b1-chan-18h-2026-12-08
type: business
provenance: source
origin: javis-learned
created: 2026-12-08
updated: 2026-12-08
---
Nhánh A việc `t_f23d2262bf38` (`wf:quản-lý-công-văn-công-an`) xử lý 5 CV trong Drive CV MOI (`folderId` `1CANEGTj5KR3M5biQBS_8YAr5lV4d70c6`): **1124, 677, 2552, C46028, 13047**.

- **Quyết định chủ ~17:27 08/12:** chạy lại B1 ghi `NHAP_HO_SO`, tạo 5 folder STT, MOVE PDF, `UPLOAD_UPDATE` sổ sống. Orchestration auto; worker `7787153a` heartbeat 17:27:19.
- **Thực tế tính đến ~17:29 08/12:** B1 **chưa xong**. CV MOI list live còn ít nhất cặp **1124** (`document (67).pdf` + `document (66).pdf`); danh sách **11 file**; chưa xác nhận MOVE hết 677 / 2552 / C46028 / 13047. Kết quả việc vẫn bản fail cũ (chưa ghi sổ, chưa folder, chưa MOVE).
- Local sẵn `md/B1-boc-tach-2026-12-07.md` + `md/B1-so-rows-2026-12-07.json`: 40 dòng, 17 KT1 có CBQL, 23 `[CHƯA XÁC ĐỊNH]`.
- Hạn (tính đến 08/12): 1124, 677, C46028 đã quá hạn; 2552 và 13047 hạn 10/12/2026.

**Áp dụng:** Không sang B2 khi Cổng 1 chưa đạt. Sau B1, xem trước bot CA vẫn chờ chủ chốt trước khi in/Zalo.


## Lịch sử
- [2026-12-08] Bị thay thế bởi [[nhanh-a-b1-chan-18h-2026-12-08]] (user đổi thông tin).
