---
type: business
provenance: assistant
origin: javis-learned
created: 2026-12-02
updated: 2026-12-02
---
Thực tế tính đến ~12:49 02/12/2026: Kanban `t_2331a520def9` (route `wf:theo-doi-cv-tra-loi-da-ky`) đóng 2 bản ký quét 12h **chưa pass kiểm chứng**.

- `22827/TCS3-KTr2` trả lời `44326/YC-CSHS` (Cty XD TM DV Biên Hòa MST `3603528363`): trợ lý tự báo dòng **870** (STT 300) W/X = 22827 / 30/11/2026, O = Đã hoàn thành.
- `22859/TCS3-KTr2` trả lời `2051/YC-ANĐT-Đ2` (Thành Phát `3603446449`, Hà Anh Phát `3603776888`): tự báo dòng **825-826** (STT 287) cùng W/X/O; dòng **827** Kim Ngoan MST `3800426265` (TCS7) giữ Không xử lý.
- Cổng 1 fail: sau UPLOAD_UPDATE cuối chưa chạy lại `validate`/charts DASHBOARD; số dòng và md5 `484f4a1f…` chỉ tự báo cáo, chưa mở sổ sống độc lập; danh sách tổng hợp làm bằng openpyxl, không theo skill `xuat-danh-sach-ho-so-ca`.

**Áp dụng:** Chưa coi 22827/22859 đã đóng. Lượt sau chạy `scripts/ghi-so-bao-cao-an-toan.py` rồi `validate` bản tải lại; đọc lại dòng 825-827 và 870. Không đụng IMG_3321/22857, JPEG 22399, Excel theo dõi 23/11.
