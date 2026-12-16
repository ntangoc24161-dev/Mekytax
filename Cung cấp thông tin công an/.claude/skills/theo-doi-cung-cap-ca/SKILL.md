---
name: Theo dõi cung cấp hồ sơ Công an
description: Bóc tách CV điều tra, tra CQT, phân tổ KT; KT1 ghi nhóm xử lý tuần tự theo công văn, cập nhật Bao_cao_cong_van.xlsx.
group: Tài chính
updated: '2026-12-08'
learned_updated: '2026-12-15'
---
## Khi nào dùng
- Khi tiếp nhận file PDF công văn yêu cầu cung cấp hồ sơ từ cơ quan Công an trong thư mục `CV MOI`.
- Cần bóc tách thông tin, tra cứu CQT quản lý, địa bàn/người nộp thuế và ghi nhận vào sổ theo dõi `Bao_cao_cong_van.xlsx`.
- Cần xuất danh sách tổng hợp chi tiết hồ sơ tài liệu hoặc rà soát đồng bộ thư mục đã hoàn tất có bản ký số (`-R`).
- Cần đọc hoặc sửa KPI sheet `DASHBOARD` (công văn / công ty TCS3, bảng tiến độ tháng).

## Chuẩn bị
- File theo dõi đích: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx` (sheet `NHAP_HO_SO`).
- File danh bạ NNT: `I:\My Drive\DB NNT.xls` (hoặc `.xlsx`, `DB NNT 03.06.2026.xls` - sheet `NNT` tra cứu CQT quản lý và pháp lý NNT). Không dùng sheet `KTR1` để gán cán bộ KT1.
- Bảng 4 nhóm KT1 và con trỏ tuần tự: `skills/in-phan-cong-kt1/references/nhom-kt1.md`, `skills/in-phan-cong-kt1/references/con-tro-nhom-kt1.md`.
- Thư mục công văn mới: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\1. CUNG CAP CONG AN NAM 2026\CV MOI`.
- Thư mục lưu trữ công văn theo năm: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\1. CUNG CAP CONG AN NAM 2026`.
- Thư mục lưu trữ file Markdown: `D:\HSO CONG AN FILE MD`.

## Quy trình
0. **Cửa kiểm sổ trước bóc tách (BẮT BUỘC, chốt 20/11/2026):**
   - Chạy `python scripts/cua-kiem-dong-bao-cao.py`.
   - Nhắc bot CA `@Kiem_soat_dieu_phoi_bot` → best-effort `javis_app_close` Excel → chờ Drive sync ~60s → **tự bóc tách/ghi**, không chờ chủ trả lời chat.
   - VPS Docker thường không tắt được Excel trên máy Windows của chủ; vẫn chạy tiếp sau nhắc + chờ sync.
   - Chỉ ghi đè đúng một file sống Drive (fileId `1OWkt_HFG4Ew-i5Gf9FpXD71gPGsXmXph`); không tạo bản dated mới trên Drive.
1. **Quét và bóc tách PDF:**
   - Kiểm tra các file trong thư mục `CV MOI`.
   - Nếu 1 file PDF chứa nhiều công văn đính kèm: tách riêng từng công văn để theo dõi độc lập như nhận riêng lẻ.
   - Trích xuất nội dung thành file `.md` lưu tại `D:\HSO CONG AN FILE MD` (tuyệt đối không lưu lẫn vào thư mục chứa PDF).
2. **Tra cứu CSDL & Cổng thông tin, kiểm tra CQT quản lý và phân Tổ Kiểm tra (kỹ năng `tra-cuu-nnt-tu-dong`):**
   - **Tra cứu CSDL & Cổng thông tin:** Tra cứu `MST` trong file `I:\My Drive\DB NNT.xls` (sheet `NNT`, cột `Tên cơ quan thuế`) hoặc fallback qua `https://masothue.com/` (trường Cơ quan thuế quản lý) để lấy tên doanh nghiệp, CQ quản lý, địa chỉ trụ sở, Phường/Xã, tình trạng ĐKKD, số/ngày thông báo đóng MST.
   - **Kiểm tra Cơ quan thuế quản lý:**
     + Thuộc TCS3 khi tên CQ khớp `TP.Biên Hòa-TCS3 Đồng Nai`, `Thuế cơ sở 3 thành phố Đồng Nai`, `TCS3`, hoặc `Chi cục Thuế khu vực Biên Hòa - Vĩnh Cửu`.
     + Nếu **KHÔNG PHẢI** TCS3: ghi nguyên văn tên CQ vào ô "Tổ KT" (Cột L sheet `NHAP_HO_SO`). Không phân tổ và không gán CBQL.
     + Nếu **DO** Thuế cơ sở 3 TP Đồng Nai (Biên Hòa - Vĩnh Cửu) quản lý: Tiến hành phân Tổ KT theo địa bàn:
       * Địa bàn **Vĩnh Cửu**: Phân công cho **Tổ KT2**.
       * Địa bàn TP Biên Hòa: Rút gọn Phường/Xã và đối chiếu theo bảng phân công địa bàn:
         - **Tổ KT1**: Long Bình, Hố Nai, Long Hưng, Phước Tân, Tam Phước (gồm các địa bàn cũ: Tân Biên, Tân Hòa, Hố Nai 3, An Hòa, Long Bình Tân...).
         - **Tổ KT2**: Tam Hiệp, Trảng Dài, Trị An, Tân An, Tân Triều, Phú Lý (gồm các địa bàn cũ: Bình Đa, Tam Hòa, Tân Hiệp, Tân Mai, Tân Tiến, Thiện Tân, Vĩnh An, Hiếu Liêm, Mã Đà, Vĩnh Tân, Tân Phong, Bình Hòa, Bình Lợi, Tân Bình, Thạnh Phú...).
         - **Tổ KT3**: Biên Hòa, Trấn Biên (gồm các địa bàn cũ: Bửu Hòa, Hóa An, Tân Hạnh, Tân Vạn, An Bình, Bửu Long, Hiệp Hòa, Hòa Bình, Quang Vinh, Quyết Thắng, Thanh Bình, Thống Nhất, Trung Dũng...).
3. **Xác định nhóm xử lý Tổ KT1 (chốt 08/12/2026):**
   - Phân Tổ KT1/KT2/KT3 giữ nguyên bước 2. Không tra sheet `KTR1` / danh bạ NNT để lấy tên cán bộ.
   - Công văn có ít nhất 1 dòng Tổ = `KT1`: giao **cả công văn** cho **một nhóm**, ghi chung cột N (`Cán bộ xử lý`) đúng một trong: `Nhóm 1`, `Nhóm 2`, `Nhóm 3`, `Nhóm 4`.
   - Không luân phiên thành viên trong nhóm, không ghi tên từng người vào cột N.
   - Thứ tự công văn KT1 mới: 1 → 2 → 3 → 4 → 1. Đọc nhóm kế tiếp rồi tăng con trỏ trong `skills/in-phan-cong-kt1/references/con-tro-nhom-kt1.md`.
   - Mọi dòng KT1 cùng số công văn nhận cùng nhóm. Dòng KT2, KT3 hoặc CQT khác trên cùng công văn: cột N để trống.
   - Ngày phân công / ngày giao (cột Q) là ngày thực hiện lệnh.
   - Hồ sơ cũ đã có tên cán bộ: giữ nguyên, không gán lại nhóm.
   - In bàn giao KT1 không làm trong skill này: chuyển skill `in-phan-cong-kt1` / `scripts/in_phieu_nhom_kt1.py` (đóng `NHÓM n (tên ngắn)` lên bản sao CV gốc).
4. **Lưu trữ hồ sơ:**
   - Tìm STT lớn nhất hiện có trong thư mục lưu trữ năm 2026.
   - Tạo thư mục theo cấu trúc: `STT. CV SO CV-CQBAN HANH-TO KT XU LY`.
   - Di chuyển file PDF vào thư mục tương ứng.
5. **Cập nhật dữ liệu:**
   - **Thứ tự vô sổ (chủ dặn 10/12/2026):** ghi công văn theo STT thư mục lưu trữ từ nhỏ đến lớn; gán STT folder trước rồi mới ghi.
   - Cột `L` = Địa chỉ (bắt buộc điền), cột `M` = Tổ KT, cột `N` = Cán bộ xử lý.
   - Ghi thông tin công văn và danh sách doanh nghiệp vào file `Bao_cao_cong_van.xlsx` tại sheet `NHAP_HO_SO`.
   - **Cột O khi nạp sổ lần đầu = `Mới`.** Bóc tách và ghi sổ chỉ là tiếp nhận. Không ghi `Đang xử lý` ở bước này. `Đang xử lý` chỉ sau khi in KT1 đã chốt hoặc Zalo KT2/KT3 đã gửi thành công (skill `in-phan-cong-kt1` / `gui-phan-cong-zalo-kt23`).
   - **Quy chuẩn ghi sổ từ VPS:** chỉ ghi chữ/số thô cột `A`–`Z`. Không đụng công thức `AE`–`BG`, không đụng sheet `DASHBOARD`/chart. Kéo công thức phụ do máy Windows khi mở file.
   - **KPI DASHBOARD (chốt 01/12/2026):** công văn giữ số dư cũ (A9=218); từ 01/12 đếm CV khi **có ít nhất 1 DN TCS3**. Công ty theo mốc mới: TCS3 theo dòng (G9=482). Ô Tổ chức/HKD TCS3 vẫn MST duy nhất. Chi tiết: `references/dashboard-kpi-tcs3.md`.
   - **Linux/VPS (BẮT BUỘC):** dùng `scripts/ghi-so-bao-cao-an-toan.py`:
     - Ô chữ (MST, tên DN, tình trạng...): `set-cells --cell J903=<MST> --cell K903=<tên> ...` hoặc `--json-file`.
     - Đổi tình trạng cột O: `set-status --row N --status "..."`.
     - Trước/sau ghi: `validate --in ...` phải `ok: true`; rồi `GOOGLEDRIVE_UPLOAD_UPDATE_FILE` đúng fileId sống `1OWkt_HFG4Ew-i5Gf9FpXD71gPGsXmXph`.
     - Cột MST ghi dạng chữ qua sharedStrings (script `set-cells`), không ghi kiểu số.
   - Cấm: `openpyxl.save` cả workbook; ZipInfo Linux mới; ElementTree serialize `sheet2`.
   - Tự động tạo bản sao lưu tại `D:\HSO CONG AN FILE MD\Bao_cao_cong_van_backup.xlsx`.
6. **Tự động lập dự thảo hồ sơ trả lời (nếu có phân công Tổ KT1):**
   - Nếu công văn có doanh nghiệp được phân công cho Tổ KT1, tự động kích hoạt kỹ năng `tra-loi-cong-van` để soạn thảo 02 file chuẩn thể thức: Công văn trả lời và Tờ trình lãnh đạo, lưu trực tiếp vào thư mục công văn tương ứng.
7. **Xuất danh sách tổng hợp chi tiết tài liệu & Đồng bộ thư mục hoàn tất:**
   - Kích hoạt kỹ năng `xuat-danh-sach-ho-so-ca` hoặc `dong-bo-thu-muc-ca` khi có yêu cầu.

## Bẫy
- **Ghi sổ khi Bao_cao đang mở / Drive chưa sync:** Excel Windows dễ báo file hỏng; luôn đóng file và chờ sync trước khi bóc tách/ghi đè.
- **Bỏ qua bước tra cứu cơ quan thuế quản lý:** Phải xác định CQT quản lý trước; nếu không thuộc Thuế cơ sở 3 TP Đồng Nai thì ghi tên CQT vào ô Tổ KT, tuyệt đối không phân tổ KT1/KT2/KT3.
- Quên quy tắc địa bàn Vĩnh Cửu: Mọi đơn vị thuộc Vĩnh Cửu do Thuế cơ sở 3 quản lý đều phân công cho Tổ KT2.
- Nhầm lẫn file theo dõi: Đảm bảo ghi đúng vào `Bao_cao_cong_van.xlsx` (sheet `NHAP_HO_SO`).
- File gộp nhiều công văn: nếu không bóc tách từng công văn sẽ bị sót việc và sai STT theo dõi.
- **Cột MST bị Excel tự chuyển sang số:** MST có số 0 đầu hoặc MST chi nhánh có dấu gạch ngang nếu ghi trực tiếp sẽ bị Excel tự rút gọn/làm mất ký tự. Luôn ép định dạng cột MST thành Text (chữ) trước khi ghi giá trị.
- **Cột STT (cột A sheet NHAP_HO_SO) dùng công thức tự tính:** khi chèn dòng mới không theo đúng thứ tự, công thức có thể tính ra STT trùng với dòng khác (thực tế gặp: STT 1740 trùng STT 202). Sau khi ghi dòng mới, luôn kiểm tra lại giá trị STT và sửa công thức cột A nếu phát hiện trùng.
- **Ghi O = Đang xử lý ngay khi bóc tách/nạp sổ:** sai. "Javis đang xử lý file" khác với tình trạng trên sổ. Script in KT1 lọc đúng dòng `Mới`, ghi sớm làm sót phiếu in và làm Dashboard tưởng đã bàn giao.

## Kiểm chứng
- Kiểm tra cột Tổ KT: NNT ngoài địa bàn quản lý hiển thị rõ tên CQT quản lý; NNT thuộc Thuế cơ sở 3 hiển thị đúng KT1, KT2, KT3 (Vĩnh Cửu là KT2).
- Cột N chỉ ghi `Nhóm 1`…`Nhóm 4` cho dòng KT1 mới; KT2/KT3/CQT khác để trống; không lấy tên từ `KTR1`.
- File `.md` xuất hiện đầy đủ trong `D:\HSO CONG AN FILE MD`.
- Cột MST hiển thị đúng số 0 đầu/dấu gạch ngang như công văn gốc, không bị rút gọn thành số; cột STT không trùng giữa 2 dòng.
- Cột O các dòng vừa nạp (chưa in, chưa Zalo) phải là `Mới`, không phải `Đang xử lý`.
- Khi đọc DASHBOARD: A9 = 218 công văn (chốt số cũ); G9 = 482 dòng công ty TCS3. Không kéo công ty về 701 mọi CQT và không cắt mốc bằng `DATE()`/`AI`.

## Lịch sử (tự học)
- [2026-09-17] Chuẩn hóa toàn bộ quy trình: bóc tách độc lập file PDF đa công văn; trích xuất địa chỉ từ phụ lục hoặc tra cứu masothue.com; tra cứu cán bộ quản lý Tổ KT1 qua sheet KTR1 file DB NNT; quy định ngày phân công là ngày thực hiện lệnh; lưu PDF vào folder riêng theo STT và tập trung toàn bộ file .md tại D:\HSO CONG AN FILE MD.
- [2026-09-22] Người dùng yêu cầu đổi file và sheet cập nhật từ `File theo doi hs CUNG CAP CA-01.04.2025.xls` (sheet `Phan cong`) sang `Bao_cao_cong_van.xlsx` (sheet `NHAP_HO_SO`). Cần cập nhật skill để quy trình phản ánh đúng file và sheet đích mới.
- [2026-09-23] Tích hợp bảng phân công địa bàn mới và cũ của các Tổ KT1, KT2, KT3 vào quy trình xác định địa bàn để tự động phân Tổ kiểm tra phụ trách.
- [2026-09-25] Bổ sung quy định tự động tạo dự thảo hồ sơ trả lời công văn (gồm công văn phúc đáp và tờ trình lãnh đạo kèm theo) ngay khi cập nhật công văn công an có phân công doanh nghiệp cho Tổ KT1 phụ trách, lưu trực tiếp vào thư mục công văn tương ứng.
- [2026-09-26] Bổ sung quy trình xuất danh sách tổng hợp chi tiết hồ sơ tài liệu ra Excel tại thư mục CV MOI (kỹ năng `xuat-danh-sach-ho-so-ca`) và quy trình rà soát đồng bộ hậu tố `-R` cho toàn bộ thư mục công văn đã có bản ký số scan (kỹ năng `dong-bo-thu-muc-ca`).
- [2026-09-26] Tích hợp kỹ năng `tra-cuu-nnt-tu-dong`: chuẩn hóa cơ chế tra cứu 2 tầng ưu tiên CSDL nội bộ DB NNT.xls (sheet NNT và KTR1), fallback cổng thông tin khi thiếu dữ liệu để phân Tổ KT và gán CBQL KT1.
- [2026-10-16] Cửa kiểm CQ thuế quản lý trước khi phân tổ: chỉ chia KT1-KT3 và gán CBQL khi thuộc TCS3 (tên DB `TP.Biên Hòa-TCS3 Đồng Nai`); Vĩnh Cửu -> KT2; CQ khác ghi nguyên văn tên CQ vào ô Tổ KT.
- [2026-11-01] Phát hiện 2 lỗi thực tế khi ghi sổ NHAP_HO_SO cho các CV 1740/2301/7267: cột MST bị Excel tự chuyển sang số làm mất số 0 đầu hoặc dấu gạch ngang (MST chi nhánh), và cột STT dùng công thức tự tính gây trùng STT khi chèn dòng ngoài thứ tự (1740 trùng 202). Bổ sung bước ép Text cho cột MST và bước kiểm tra lại STT sau khi ghi.
- [2026-11-01] Phiên làm việc 2026-10-27 đến 2026-11-01 xử lý các CV 1740, 2301, 7267 phát hiện 2 lỗi thực tế khi ghi sổ NHAP_HO_SO mà skill cũ chưa cảnh báo: (1) Excel tự chuyển cột MST có số 0 đầu hoặc MST chi nhánh có dấu gạch ngang thành số, làm mất ký tự - phải ép cột MST thành Text trước khi ghi; (2) cột STT
- [2026-11-20] Cửa kiểm đóng Bao_cao + chờ Drive sync trước khi bóc tách/ghi sổ; chỉ giữ một file sống trên Drive.
- [2026-11-20] VPS sau nhắc bot CA: tự đóng (best-effort) + tự chạy tiếp, không chờ chat; script `cua-kiem-dong-bao-cao.py`.
- [2026-11-20] VPS bắt buộc `scripts/ghi-so-bao-cao-an-toan.py` (validate/set-status/set-cells) trước khi upload Drive.
- [2026-12-01] DASHBOARD: công văn chốt 218 (trước 01/12 mọi CQT, từ 01/12 CV có ít nhất 1 DN TCS3). Công ty đổi theo mốc mới = 482 dòng TCS3. Ô Tổ chức/HKD = 374+10 MST. Chi tiết `references/dashboard-kpi-tcs3.md`.
- [2026-12-08] KT1: bỏ tra `KTR1`; mỗi công văn một nhóm (cách A), cột N ghi chung `Nhóm 1`…`Nhóm 4`, không luân phiên thành viên. In: skill `in-phan-cong-kt1` đóng `NHÓM n (tên ngắn)` lên bản sao CV.
- [2026-12-15] Anh chốt: bóc tách + nạp sổ thì cột O = `Mới`. Chưa in, chưa Zalo thì không ghi `Đang xử lý`.
