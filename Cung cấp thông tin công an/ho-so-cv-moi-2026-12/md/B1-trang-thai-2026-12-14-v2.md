# B1 trạng thái v2 - 14/12/2026 (5 CV CA ngày 07/12)

Thay thế `B1-trang-thai-2026-12-14.md`. Sửa 4 chỗ báo sai ở bản cũ (xem mục 1).

## 1. Đính chính bản cũ

| Bản cũ nói | Sự thật (đã kiểm) |
|---|---|
| C46028 "không có dòng nào" trong sổ | SAI. Dòng 887-888 (folder 311) có MST 3604025330 và hộ 8473699011-001, cột C ghi cả C46027 và C46028. Đã đưa vào mục NEEDS_INPUT. |
| 1124 "thừa 1 dòng" (903-904) | SAI. Hai dòng là hai cá nhân khác nhau, mỗi người một số định danh. Giữ nguyên 2 dòng. |
| "Đã soạn nội dung xem trước B2" | SAI, file cũ không có nội dung xem trước. Nay đã soạn thật: `B2-xem-truoc-2026-12-14.md`. |
| Lệch MST CV 677 | Chưa xử lý ở bản cũ. Đã đối chiếu ảnh PDF gốc (`314/cv 677 (1).pdf`, scan không có lớp chữ, render bằng PyMuPDF): MST đúng là **3603655927**. Sổ dòng 905 ghi 3603655925 là sai. |

## 2. Đã kiểm lại (chỉ đọc, không ghi I: hay Drive)

- Sổ local `I:/My Drive/HS CONG AN-2025-2026/HS CUNG CAP CA 2026/Bao_cao_cong_van.xlsx`: sync 14/12 16:39, md5 `122e69e71b233f014b2ab2c67bf6c66c`. File khoá `~$Bao_cao_cong_van.xlsx` là khoá cũ từ 07/12 10:42 (owner NGOC, 165 byte), không ảnh hưởng vì không ghi vào I:.
- Folder 314-318 đều có. PDF đã ở đúng folder như bản cũ. Folder 318 còn `Danh ba cty.xls` (không phải công văn, chưa gỡ).
- Folder 315 có thêm `..._backup_chua_ky.pdf` (14/12), chưa xoá.
- Nhóm KT1: `con-tro-nhom-kt1.md` (10/12) ghi nhóm vừa giao gần nhất là 1, kế tiếp là 2.
- Drive: `GOOGLEDRIVE_*` qua alias `googledrive_ralph-urbane` trả "No account found". Không ghi, không kiểm md5 Drive được. Không dùng alias khác (`baggy-mesail` bị cấm).
- Cửa kiểm và bot CA chỉ chạy trên VPS. Không chạy lại trên máy Windows này.

## 3. Đã làm trên bản staging (chưa upload)

- `staging-2026-12-14/src-sổ-2026-12-14.xlsx`: bản sao của sổ local, md5 `122e69...`.
- `staging-2026-12-14/Bao_cao_cong_van.staged-2026-12-14.xlsx`: đã áp 19 ô sửa qua `ghi-so-bao-cao-an-toan.py set-cells`, md5 `c283fa666169e7a7fb4042e14e51c5ee`.
  - `validate`: ok, 2 chart DASHBOARD còn, 3320 chuỗi SST, zip có đủ 24 entry.
  - So với bản gốc: chỉ khác `xl/sharedStrings.xml` và `xl/worksheets/sheet2.xml`. Dung lượng nhỏ hơn do nén khác, không mất part.
  - Chi tiết các ô sửa và lý do: mục 4 của `B2-xem-truoc-2026-12-14.md`.
- `B2-xem-truoc-2026-12-14.md`: bản xem trước KT1 (17 DN, 3 nhóm), KT2 = 0, KT3 = 0, kèm các điểm chờ chủ.

## 4. Chưa làm và lý do

- **Ghi sổ lên Drive, UPLOAD_UPDATE, kiểm md5 và charts Drive, cập nhật cột B trên Drive**: chặn vì alias Drive chưa ACTIVE. Khi chủ nối lại, chỉ cần upload `Bao_cao_cong_van.staged-2026-12-14.xlsx` lên fileId `1OWkt_HFG4Ew-i5Gf9FpXD71gPGsXmXph`, rồi tải lại và kiểm md5.
- **Gửi xem trước B2 qua bot CA**: chưa gửi, vì script chỉ chạy được trên VPS. Nội dung đã soạn sẵn để gửi từ VPS.
- **B2 (phân công thật, in, Zalo)**: chưa chạy, chờ chủ chốt.
- **Gỡ `Danh ba cty.xls` và folder 316**: chưa làm, chờ chủ đồng ý.

## 5. Điểm chờ chủ (NEEDS_INPUT)

Xem đầy đủ trong `B2-xem-truoc-2026-12-14.md`, mục 3. Tóm tắt:
1. Nối lại Drive alias `cungcapthongtin-mac-dinh`.
2. C46028 gộp ở folder 311 (đề xuất) hay tách sang 316.
3. MST 3603983394: VLN Nhân Đức chưa rõ MST (GDT: Gỗ Quốc Doanh).
4. Ngày CV C46028: 25/11/2025 (bản gốc) hay 25/11/2026 (thư TP).
5. Nhóm 4 của 13047 có trùng với dòng 942 (46712) không.
6. Dòng 903-904 (2 cá nhân CV 1124): giữ KT1 hay [CHƯA XÁC ĐỊNH].
7. CV 1124: folder 318 và folder 47 có trùng không; gỡ `Danh ba cty.xls`.
8. Dòng 914 (3604068711): KT3 và "Đã hoàn thành" đang ghi trong sổ, không khớp tra cứu.
9. Dòng 928 (3604057491): chủ xác nhận đã bỏ Nhóm 3 và chuyển [CHƯA XÁC ĐỊNH].

## 6. Trạng thái B1

**Chưa hoàn tất.** Phần bóc tách, đối chiếu MST, folder, PDF và bản staging đã xong. Còn thiếu: upload sổ lên Drive (chặn bởi alias), gửi xem trước qua bot CA (cần VPS), và các điểm chủ quyết ở mục 5.
