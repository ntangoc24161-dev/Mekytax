---
type: business
provenance: source
origin: javis-learned
created: 2026-12-06
updated: 2026-12-06
---
Nhánh A cron 12h 06/12/2026 (việc `t_e3dc7ddbe8a6`, route `wf:quản-lý-công-văn-công-an`) xử lý 1 hồ sơ CV Công an mới trong Drive CV MOI (`folderId` `1CANEGTj5KR3M5biQBS_8YAr5lV4d70c6`, account `googledrive_ralph-urbane`).

- File: `46712YC-CSHS 14639.pdf` (Drive id `1iHLLYjVdmUdCq_3ow9ZPGkYxl5nrsLIx`); vault `ho-so-cv-moi-2026-12/pdf/46712YC-CSHS-14639.pdf`; OCR tạm `ho-so-cv-moi-2026-12/md/TMP-OCR-46712-YC-CSHS-2026-12-06.txt`.
- Cơ quan: CQCSĐT (CSHS) Công an TP Đồng Nai; số **46712/YC-CSHS**; DN Cty TNHH TMDV XNK Hoàng Dung Phát / Cơ khí chính xác HDP, MST **3603545672** (theo nhật ký quét 06/12).
- Cửa kiểm sổ: READY continue (`scripts/cua-kiem-dong-bao-cao.py`).
- **Thực tế tính đến ~12:29 06/12/2026:** B1 (Khai thác dữ liệu hồ sơ) chưa qua kiểm chứng sau 3 lượt - chưa ghi dòng `NHAP_HO_SO`, chưa tạo folder STT, chưa MOVE PDF, chưa cập nhật cột B, chưa làm B2. Quy trình dừng, không chạy bước sau.
- Nhiệm vụ yêu cầu: hoàn tất đủ checklist B1 mới được báo xong; ô chưa chắc vẫn ghi dòng với `[CHƯA XÁC ĐỊNH]`. Thiếu kết nối Composio `ralph-urbane` chỉ là trở ngại, không đủ để bỏ checklist B1.
