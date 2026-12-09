---
superseded_by: nhanh-a-b1-5-cv-chua-xong-2026-12-08
type: business
provenance: source
origin: javis-learned
created: 2026-12-07
updated: 2026-12-07
---
Nhánh A cron 12h 07/12/2026 (việc `t_f23d2262bf38`, route `wf:quản-lý-công-văn-công-an`) xử lý 5 CV Công an mới trong Drive CV MOI (`folderId` `1CANEGTj5KR3M5biQBS_8YAr5lV4d70c6`): **1124/CQĐT-CSKT-Đ2**, **677/PC03-Đ3**, **2552/CAP-PCTP**, **C46028/CSKT-Đ7**, **13047/CSKT-Đ3**.

- Cửa kiểm sổ: READY.
- **Thực tế tính đến ~12:32 07/12/2026:** B1 (Khai thác dữ liệu hồ sơ) chưa qua kiểm chứng sau 3 lượt - chưa có bằng chứng ghi ~40 dòng `NHAP_HO_SO` (tách theo DN: 1+4+6+2+27), chưa `UPLOAD_UPDATE`, chưa tạo 5 folder STT, chưa MOVE PDF khỏi CV MOI, chưa cập nhật cột B; chưa sang B2.
- Nguyên nhân hạ tầng: Composio thiếu `googledrive_ralph-urbane`; `googledrive_baggy-mesail` active nhưng 403 insufficient scopes trên sổ sống và CV MOI; hai kết nối khác đang initializing.
- Ghi chú kiểm chứng: báo cáo có chỗ thiếu (file B1-boc-tach ghi đã gửi xem trước/ảnh số CV C46028 qua bot CA); câu "40 dòng / 5 CV" dễ hiểu nhầm - 40 là dòng DN.

**Áp dụng:** Khôi phục Drive `ralph-urbane` rồi chạy lại đủ checklist B1 trước khi B2; đối chiếu 40 dòng với PDF (đặc biệt MST trùng 3603983394) làm được song song không cần Drive.

## Cập nhật 08/12/2026 12h
Drive `cungcapthongtin-mac-dinh` (alias ralph-urbane) ACTIVE; 5 cặp PDF vẫn trong CV MOI. Cron 12h đã `javis_task op=answer` việc `t_f23d2262bf38` để quay lại hàng đợi và làm lại B1 với account này.


## Lịch sử
- [2026-12-08] Bị thay thế bởi [[nhanh-a-b1-5-cv-chua-xong-2026-12-08]] (user đổi thông tin).
