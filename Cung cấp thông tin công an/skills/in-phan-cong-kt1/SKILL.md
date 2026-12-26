---
name: in-phan-cong-kt1
description: In phân công KT1: đóng NHÓM n (tên ngắn), công ty KT1, ngày giao lên bản sao CV; dòng "Tổng hợp chung" nêu tên + MST DN KT2/KT3 nếu CV còn; phiếu nội bộ tờ riêng; xem trước rồi chốt Đang xử lý.
group: Năng suất
---

# In phân công KT1

## Khi nào dùng
- Người dùng yêu cầu: "in phân công KT1", "in phiếu phân công", "xuất file in KT1" (qua chat Javis hoặc Telegram).
- Cần in hàng loạt công văn Công an giao Tổ KT1 trạng thái "Mới" để đưa cho nhóm cung cấp.
- Chốt 08/12/2026: theo **nhóm** và **từng công văn**. 17:26: đóng tên nhóm, công ty, ngày giao lên bản sao CV gốc. 20:16: sau tên nhóm thêm tên ngắn thành viên trong ngoặc đơn.

## Chuẩn bị
- File sổ theo dõi: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx` (sheet `NHAP_HO_SO`).
  - Cột B (index 1): Số thư mục lưu trữ (folder STT).
  - Cột C (index 2): Số công văn.
  - Cột D (index 3): Ngày công văn.
  - Cột J (index 9): Mã số thuế (MST).
  - Cột K (index 10): Tên doanh nghiệp / Người nộp thuế.
  - Cột M (index 12): Tổ Kiểm tra phụ trách (lọc `KT1`).
  - Cột N (index 13): Cán bộ xử lý.
  - Cột O (index 14): Tình trạng hồ sơ (lọc `Mới`, cập nhật sang `Đang xử lý`).
  - Cột Q (index 16): Ngày phân công xử lý / ngày giao cần cung cấp.
- Bảng 4 nhóm: `references/nhom-kt1.md`. Con trỏ tuần tự: `references/con-tro-nhom-kt1.md`.
- Thư mục công văn gốc năm 2026: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\1. CUNG CAP CONG AN NAM 2026`.
- Script lượt mới: `scripts/in_phieu_nhom_kt1.py`.
- Script cũ `scripts/in_phan_cong_kt1.py` (dòng `CB: ... | MST: ...`): **không dùng**.
- Thư mục lưu trữ kết quả:
  - Google Drive: `I:\My Drive\KIEM SOAT HSO CUNG CAP\IN PHAN CONG\` (tài khoản Drive `cungcapthongtin.tcs3tdn`).
  - Cục bộ: `D:\SECOND BRAIN\javis-os\brains\Cung cấp thông tin công an\exports\in-phan-cong-kt1\`.

## Quy trình
1. **Quét dữ liệu sổ theo dõi:**
   - Mở sheet `NHAP_HO_SO` trong file `Bao_cao_cong_van.xlsx`.
   - Lọc các dòng có Tổ KT = `KT1` và Tình trạng = `Mới`.
   - Cột N phải là `Nhóm 1` / `Nhóm 2` / `Nhóm 3` / `Nhóm 4`. Thiếu nhóm (trống, tên người kiểu cũ chưa chuyển, "N cty đính kèm" chưa rõ): **dừng, lập danh sách báo bổ sung**, không tự gán nhóm lúc in.
2. **Bản in cho nhóm = bản sao công văn gốc, đóng chữ phân công lên trang 1:**
   - Lấy PDF gốc trong thư mục folder (ví dụ `C46027-CSKT.pdf`). **Không ghi đè file gốc.**
   - Đóng lên mép trên trang 1, chữ đậm, thanh trắng gọn: **tên nhóm kèm tên ngắn** (`NHÓM 1 (Quân, Hương, Miên, Tuấn)`), **MST + tên công ty KT1**, **ngày giao cần cung cấp** (cột Q).
   - Tên ngắn lấy `references/nhom-kt1.md`. Chỉ liệt kê DN Tổ = `KT1`. Không đóng họ tên đầy đủ hay số máy.
   - **Dòng "Tổng hợp chung" KT2/KT3 (quy tắc chung, chốt 26/12/2026, thay phương án 4 của 23/12):** nếu cùng số công văn còn DN Tổ `KT2`/`KT3`, thêm **một dòng** dưới danh sách DN KT1 nêu tên và MST từng DN, ví dụ `Tổng hợp chung: 1 DN KT2 - CT TNHH ... (MST ...); 1 DN KT3 - CT TNHH ... (MST ...).` Không đổi phiếu nội bộ. Script `in_phieu_nhom_kt1.py` đã áp quy tắc này.
   - Trang lẻ thì thêm trang trắng cuối (in hai mặt).
3. **Phiếu bàn giao nội bộ (tờ riêng):**
   - Gom theo cột N (nhóm). Trong mỗi nhóm, tách **từng số công văn**.
   - Tờ riêng: `NHÓM n (tên ngắn)` + số máy (nếu có) + họ tên đầy đủ thành viên; từng CV: số CV, ngày giao, MST, tên công ty (**chỉ DN KT1**).
   - Xuất `exports/in-phan-cong-kt1/Nhom_<n>.pdf`. Không dùng phiếu này làm bản in đưa nhóm.
4. **Ghép và xuất file in tổng hợp:**
   - File in cho nhóm: ghép các bản sao CV đã đóng chữ.
   - Tên file: `Phan cong xu ly KT1 theo nhom tu dong <đầu> den dong <cuối> ngay in <dd-mm-yyyy>.pdf`.
   - Lưu đồng thời vào Drive `IN PHAN CONG` và `exports/in-phan-cong-kt1/`.
5. **Báo cáo và chờ xác nhận chốt in (BẮT BUỘC xem trước qua Telegram, chốt 18/11/2026):**
   - Báo cáo số dòng, số công văn, danh sách nhóm và số trang trên chat web.
   - **KHÔNG gửi file PDF công văn gốc hay bản in qua Telegram/Zalo (quy tắc chủ, 26/12/2026).** Chỉ gửi đoạn trích liên quan đến điểm cần xác nhận, dạng tin chữ qua bot CA **`@Kiem_soat_dieu_phoi_bot`**:
     `python "/brains/Cung cấp thông tin công an/scripts/gui-telegram-bot-ca.py" --text "[XEM TRƯỚC] Phân công KT1 ... (trích)"`.
     Script từ chối PDF và mọi file ngoài `ho-so-cv-moi-2026-12/xem-truoc/`, và ghi nhật ký `gui-log.jsonl`. Chỉ báo "đã gửi" khi log có `ok: true`.
     **Không** dùng `POST /telegram/send-file` (bot Javis chính).
   - **Dừng lại.** Chỉ in / bàn giao khi người dùng ra lệnh "chốt in" / "OK".
6. **Cập nhật trạng thái sang "Đang xử lý" ngay sau khi chốt in thành công:**
   - Trước khi ghi: chạy `python scripts/cua-kiem-dong-bao-cao.py` (đóng Excel best-effort + chờ Drive sync).
   - Cập nhật cột O từ "Mới" sang "Đang xử lý", giữ biểu đồ Dashboard:
     - **Windows có Excel:** `python scripts/in_phan_cong_kt1.py --apply` qua Excel COM (`win32com.client.DispatchEx`).
     - **Linux/VPS (BẮT BUỘC dùng script an toàn):**
       1. Tải sổ sống Drive (fileId `1OWkt_HFG4Ew-i5Gf9FpXD71gPGsXmXph`, account `googledrive_ralph-urbane`) về file tạm.
       2. `python scripts/ghi-so-bao-cao-an-toan.py set-status --in <tạm> --out <tạm> --row <dòng> [--row ...] --status "Đang xử lý"`
       3. `python scripts/ghi-so-bao-cao-an-toan.py validate --in <tạm>` (phải `ok: true`).
       4. `GOOGLEDRIVE_UPLOAD_UPDATE_FILE` đúng fileId sống (không tạo bản dated mới).
       5. Tải lại Drive → `validate` lần nữa.
   - Cấm: `openpyxl.save` cả workbook; viết ZipInfo Linux mới; serialize sheet bằng ElementTree; ghi khi Excel đang mở.
   - Không đổi trạng thái trước khi người dùng chốt.
   - Chỉ đổi cột O cho **dòng KT1** trong gói in. DN KT2/KT3 trên ghi chú overlay không đổi trạng thái qua bước này (bàn giao thật vẫn qua `gui-phan-cong-zalo-kt23`).

## Các lệnh thực thi
- `python scripts/in_phieu_nhom_kt1.py` : xuất bản in đã đóng chữ + phiếu nội bộ.
- `python scripts/ghi-so-bao-cao-an-toan.py set-status --in ... --out ... --row N --status "Đang xử lý"` : ghi cột O an toàn trên VPS.
- `python scripts/ghi-so-bao-cao-an-toan.py validate --in ...` : kiểm SST / namespace / ZipInfo / chart trước khi upload.
- Không chạy `scripts/in_phan_cong_kt1.py` (dòng `CB: ...`) cho phân công mới.

## Bẫy
- **Ghi đè file gốc trong thư mục CV:** overlay chỉ trên bản sao in; file gốc (ví dụ `C46027-CSKT.pdf` folder 311) phải nguyên.
- **Đóng họ tên đầy đủ lên CV:** chỉ `NHÓM n (tên ngắn)`, MST/tên công ty KT1, ngày giao (+ dòng dòng "Tổng hợp chung" KT2/KT3 nếu có). Tên ngắn: Nhóm 1 Quân-Hương-Miên-Tuấn; 2 Tùng-Ngoan-Hiền-Nguyệt; 3 Hà-Thu Hà-Trâm-Thông; 4 Lân-Như-Trinh-Sơn.
- **Liệt kê tên DN KT2/KT3 lên phiếu nội bộ:** không làm. Quy tắc chung chỉ cho phép tên + MST DN KT2/KT3 trên dòng "Tổng hợp chung" của overlay; phiếu nội bộ vẫn chỉ DN KT1.
- **Dùng phiếu `Nhom_n.pdf` làm bản in đưa nhóm:** phiếu là tờ nội bộ; bản in nhóm là CV đã đóng chữ.
- **Thiếu nhóm trên cột N:** không suy ra từ `KTR1`, không chia thành viên trong nhóm lúc in.
- **Tiến trình Excel giữ lock file:** đóng Excel / chờ Drive sync trước khi ghi cột O.
- **Ghi đè trạng thái trước khi kiểm tra:** chỉ đổi `Đang xử lý` khi người dùng xác nhận "chốt in".

## Lịch sử (tự học)
- [2026-11-06] Xây dựng kỹ năng in đồng loạt công văn giao Tổ KT1: tạo PDF chẵn trang cho từng cán bộ, chèn dòng phân công tự co giãn font trên đầu trang 1.
- [2026-11-06] Chuẩn hóa tên file in tổng hợp dạng `Phan cong xu ly KT1 tu dong <đầu> den dong <cuối> ngay in <dd-mm-yyyy>.pdf` và tự động đẩy lên Google Drive `I:\My Drive\KIEM SOAT HSO CUNG CAP\IN PHAN CONG\`.
- [2026-11-06] Chốt trạng thái sau khi in là "Đang xử lý" (không dùng "Đang thực hiện"); thêm cơ chế đóng an toàn Excel trước khi cập nhật COM để tránh treo tiến trình.
- [2026-11-18] Thống nhất với KT2/KT3: mọi phân công đều xem trước rồi mới chốt; sau chốt mới cập nhật sổ sang `Đang xử lý`.
- [2026-11-18] Ghi sổ theo nền tảng: Linux/VPS = Drive Composio ralph-urbane + vá XML; Windows = Excel COM `--apply`.
- [2026-11-18 15:27] Kênh xem trước chốt là **Telegram** (send-file); người dùng chọn "OK quy trình lần sau".
- [2026-11-20] Chuyển xem trước sang bot CA `@Kiem_soat_dieu_phoi_bot` (`scripts/gui-telegram-bot-ca.py`).
- [2026-11-20] Cửa kiểm đóng Bao_cao + chờ Drive sync trước khi cập nhật sổ.
- [2026-11-20] VPS bắt buộc `scripts/ghi-so-bao-cao-an-toan.py` (ZipInfo Windows + SST khớp + namespace sheet2) trước `UPLOAD_UPDATE`.
- [2026-12-08] Phiếu bàn giao theo nhóm, từng công văn, ngày giao, MST, tên công ty. Không in theo cán bộ. Script cũ ngưng dùng cho lượt mới.
- [2026-12-08 17:24] Lệnh tạm: không gán tên nhóm lên công văn. Đã đảo lúc 17:26.
- [2026-12-08 17:26] Anh chốt ghi đè tên nhóm, thông tin công ty và ngày giao cần cung cấp lên công văn gốc khi in cho nhóm. Overlay trên bản sao; file gốc trong thư mục CV giữ nguyên.
- [2026-12-08 20:16] Anh chốt bổ sung tên ngắn gọn sau phần nhóm, trong ngoặc đơn. Ví dụ `NHÓM 1 (Quân, Hương, Miên, Tuấn)`.
- [2026-12-26] Chốt đổi quy tắc chung: dòng KT2/KT3 trên overlay ghi "Tổng hợp chung" kèm tên + MST từng DN (thay cách chỉ đếm số DN của 23/12). Áp cho script và skill; phiếu nội bộ không đổi.
- [2026-12-23] Anh chọn phương án 4: trên bản đóng chữ CV thêm **một dòng ghi chú ngắn** nếu cùng CV còn DN KT2/KT3 (`Ghi chú: CV còn N DN KT2, M DN KT3 (không giao nhóm này).`); không đổi phiếu nội bộ; không liệt kê tên DN KT2/KT3; chốt in chỉ cập nhật dòng KT1.
