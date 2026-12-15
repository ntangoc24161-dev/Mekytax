# B1 trạng thái 5 CV Công an 07/12/2026 - bản v3, 14/12/2026

**Kết luận: B1 CHƯA HOÀN TẤT.** Phần đối chiếu, phân nhóm và bản xem trước đã xong. Chưa ghi được sổ lên Drive, chưa có bằng chứng upload và md5, chưa gửi được bản xem trước qua bot CA.

Bản v3 thay thế bản v2 (`B1-trang-thai-2026-12-14-v2.md`). Bản v2 dựa trên staging đã hủy, nên không dùng.

## Checklist B1

| Bước | Kết quả | Ghi chú |
|---|---|---|
| (0) Cửa kiểm `scripts/cua-kiem-dong-bao-cao.py` | Đã chạy, exit 0, READY sau 60 giây | Cảnh báo: không đóng được Excel trên máy này. `EXCEL.EXE` (PID 27756) vẫn đang mở sổ. Telegram không gửi được (thiếu `channel_accounts`). Ghi nhận cảnh báo, không coi là lý do dừng. |
| (1) Tiếp nhận, bóc tách `.md` | Đã có từ 08/12 (`B1-boc-tach-2026-12-07.md`) | Không bóc lại. |
| (2) Tra DB NNT, phân Tổ | **Đã tra lại toàn bộ 41 dòng** từ `I:\My Drive\DB NNT.xls` (sheet NNT, 49.039 dòng) | Kết quả: 3604068711 (dòng 914) là TCS3 KT3, không phải "không khớp" như bản cũ ghi. 3603655925 (dòng 905) là TCS3 KT3, giữ. 3604057491 (dòng 928) là TCS3 KT1, giữ. 3603983394 (dòng 916 và 933) không có trong DB. 1124 (903-904) không có trong DB. |
| Nhóm KT1 (cột N, cách A) | Giữ đúng quyết định 10/12 11:46 | 13047 = Nhóm 3 (15 DN). C46028 = Nhóm 1 (1 DN). 2552 = Nhóm 2 (2 DN). 1124 chưa nhóm (anh quyết). |
| (3) Ghi sổ `NHAP_HO_SO` | **Chưa ghi lên Drive** | Sổ local `I:\...\Bao_cao_cong_van.xlsx` (14/12 16:39) đã đúng với các quyết định. Không cần ghi thêm, nhưng vẫn phải ghi/kiểm md5 khi có quyền Drive. Lý do chưa upload: xem mục dưới. |
| (4) Folder và cột B | Đã có: 311, 314, 315, 317, 318. Cột B đã điền cho cả 41 dòng | Thư mục 316 (C46028) có PDF nhưng không có dòng sổ riêng (xem anh quyết). Chưa kiểm được md5 của bản Drive. |
| (5) Số mờ, NEEDS_INPUT | Đã liệt kê trong B2 v3, mục 4 | Không chặn ghi sổ. |
| Bot CA gửi bản xem trước | **Thất bại** | `gui-telegram-bot-ca.py` báo `No module named 'telegram_bot'`. Script cần `/app/server` (chỉ có trên VPS). Chưa gửi. |
| B2 | Chưa chạy, chưa in, chưa gửi Zalo | Đúng chỉ đạo. |

## Lý do chưa ghi lên Drive

- Composio `list` (14/12): **không có alias `cungcapthongtin-mac-dinh`**. Chỉ có `googledrive_baggy-mesail` là ACTIVE. Alias này không phải alias được chỉ định, nên không dùng thay.
- Kết quả trước đó ("No account found") phù hợp với việc alias chưa được nối.
- Không tạo link kết nối mới để tránh thêm link treo.

**Điều kiện để B1 đạt:** anh nối lại alias `cungcapthongtin-mac-dinh` (trong Kết nối). Khi có quyền, tôi kiểm md5 sổ Drive trước ghi, cập nhật cột B nếu cần, upload (UPLOAD_UPDATE), kiểm md5 sau ghi và 2 chart, rồi gửi bản xem trước qua bot CA (cần chạy trên VPS).

## Số dòng sổ đã kiểm

41 dòng: 887-888 (2), 903-904 (2), 905-908 (4), 909-914 (6), 915-941 (27).

Bản trước ghi "40 dòng". Con số đó sai.

## NEEDS_INPUT (chi tiết trong B2 v3 mục 4)

1. Nối lại alias Drive `cungcapthongtin-mac-dinh`.
2. MST 3603983394 trùng (dòng 916 VLN Nhân Đức, dòng 933 Gỗ Quốc Doanh), không có trong DB.
3. Ngày CV C46028 (25/11/2025 hay 25/11/2026).
4. C46028: gộp với C46027 ở folder 311 hay tách. Thư mục 316 đang có PDF nhưng không có dòng sổ.
5. CV 1124: giữ KT1 chưa nhóm, đổi Tổ, hay giao nhóm. Số CV mờ cần đối chiếu.
6. HKD 8473699011-001 (dòng 888): xác nhận Tổ HKD5.
7. Các DN ngoài TCS3 không có trong DB: chỉ giữ nguyên theo sổ.
8. Ánh Dương Xanh (dòng 914): sổ "Đã hoàn thành" nhưng chưa có số và ngày CV trả lời.

## Hạn

13047 và 2552 hạn 10/12, đã quá hạn 4 ngày. 677 quá hạn gần 3 tháng. 1124 quá hạn từ 25/02/2026.

## Việc chưa làm, nêu rõ

- Không ghi Drive, không md5 Drive, không kiểm chart trên bản Drive.
- Không gửi bot CA, không gửi Zalo.
- Không đổi cột O. Không chạy B2.
- Bản staging cũ (sai) đã cách ly, không xóa: `ho-so-cv-moi-2026-12/md/staging-2026-12-14/_huy-khong-dung/Bao_cao_cong_van.staged-2026-12-14.xlsx`. Không upload. Script tạm và dữ liệu tra cứu nằm ở `staging-2026-12-14/tmp-scripts/` (thư mục gốc brain).
