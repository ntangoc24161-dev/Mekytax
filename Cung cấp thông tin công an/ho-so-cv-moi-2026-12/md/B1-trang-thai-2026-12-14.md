# B1 trạng thái kiểm tra 14/12/2026 (5 CV CA ngày 07/12)

Phạm vi: 13047, 2552, C46028, 677, 1124. Không bóc tách lại từ đầu. B2 CHƯA CHẠY.

## Đã kiểm (đọc local I:, sổ sync lúc 14/12 16:39, md5 122e69e71b233f014b2ab2c67bf6c66c)

| Hạng mục | Kết quả |
|---|---|
| Cửa kiểm (`scripts/cua-kiem-dong-bao-cao.py`) | Chạy 14/12: không gửi được nhắc bot CA (thiếu `channel_accounts`), không đóng được Excel (thiếu `plugin`, `mcp_hub`). Chờ 60s, READY. Cảnh báo, không chặn B1. |
| Folder năm 2026 | 314 (677), 315 (2552), 316 (C46028), 317 (13047), 318 (1124) đều tồn tại. |
| PDF đã chuyển | 314: 2 PDF. 315: 2 PDF (+1 bản `_backup_chua_ky` 14/12). 316: 2 PDF. 317: 2 PDF (gồm 6872.pdf). 318: 2 PDF (thư TP + CA 1124) + `Danh ba cty.xls` (không phải công văn, cần gỡ). |
| CV MOI | Không còn 5 CV này. |
| Sổ NHAP_HO_SO dòng 903-942 | LỆCH: 1124 chiếm 2 dòng (903-904); 677 ở 905-908; 2552 ở 909-914; 13047 ở 915-941 (27 dòng, khớp 27/27 MST). C46028 (316) KHÔNG có dòng nào. Dòng 942 là CV 46712 (folder 313), không thuộc đợt này. |
| MST 3604025330 (C46028) | Đang nằm ở dòng 887-888, folder 311 (CV C46027, Nhóm 1). Trùng với kế hoạch folder 316. |
| Nhóm KT1 | 13047 trong sổ có 15 dòng KT1 (kế hoạch 08/12 là 14). Nhóm 3 đang gán cho 13047, kế hoạch 08/12 là Nhóm 4. Cần đối chiếu lại trước B2. |
| Drive (md5, version) | CHƯA XÁC MINH. Alias `cungcapthongtin-mac-dinh` (`googledrive_ralph-urbane`) không còn trong danh sách kết nối ACTIVE. Không dùng `baggy-mesail` theo quy định. |
| Ghi sổ | KHÔNG GHI. Chưa sửa dòng nào trên Drive và trên bản local. |

## Chưa làm / chặn
- Sửa khối 903-942 (chèn 2 dòng C46028, gỡ lệch 1124, tách dòng 46712 khỏi đợt này): chờ kết nối Drive ACTIVE.
- Gửi xem trước qua bot CA: thất bại trên máy này (`scripts/gui-telegram-bot-ca.py` chỉ chạy trên VPS).
- Gỡ `Danh ba cty.xls` khỏi folder 318: chờ chủ xác nhận.

## NEEDS_INPUT
1. Kết nối Drive alias `cungcapthongtin-mac-dinh` (googledrive_ralph-urbane): nối lại, rồi list ACTIVE.
2. MST 3603983394: CA ghi cho 2 DN (VLN Nhân Đức STT 2, SX XNK Gỗ Quốc Doanh STT 19). GDT (VietQR) xác nhận là Gỗ Quốc Doanh. Cần CA xác nhận MST của VLN Nhân Đức.
3. Ngày CV C46028: bản gốc in 25/11/2025 (dòng năm có gạch), thư TP ghi 25/11/2026. Cần bản giấy hoặc scan rõ.
4. Số CV mờ: C46028 (số viết tay, theo thư TP là C46028/CSKT-Đ7). CV 2552 bản gốc để trống số và ngày.
5. MST 3604025330 (C46028) đang ở folder 311 và folder 316: chủ chọn giữ 1 folder, hay tách.
6. CV 1124: có trùng folder 47 không, và còn xử lý không.
7. Nhóm KT1 của 13047 (14 hay 15 dòng; Nhóm 3 hay Nhóm 4): chốt trước B2.

## Bước tiếp (khi có Drive ACTIVE)
1. Đọc metadata sổ (md5, version) và tải lại.
2. Sửa khối 903-942 theo JSON B1 (thêm 2 dòng C46028, bỏ dòng 46712 khỏi khối), ghi bằng `ghi-so-bao-cao-an-toan.py`, UPLOAD_UPDATE, kiểm md5 và charts.
3. Cập nhật cột B cho đủ các dòng của 5 CV.
4. Gửi lại xem trước B2 khi có máy chạy được bot CA (VPS).
