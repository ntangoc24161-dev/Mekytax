---
name: Phân tích hồ sơ kiểm tra thuế
description: "Quy trình 1.4: 6 tệp KQ1.1-KQ3, 80 quy tắc; sao mẫu rồi điền; KQ2 chỉ số liệu, kết luận chỉ ở KQ3."
group: Tài chính
updated: '2026-10-23'
learned_updated: '2026-10-23'
---

# Phân tích hồ sơ kiểm tra thuế (Chuẩn v1.4)

Tài liệu gốc: `references/Quy_trinh_3_giai_doan_va_mau_bieu_chot_v1.4.md` và `references/Prompt_P7_AI_chi_dung_bo_quy_trinh_1.4.md`.

Mẫu sao chép (không dựng lại cấu trúc): `thu-muc-mau-ho-so-doanh-nghiep/MAU_FILE_TONG_HOP/` gồm `KQ1.1_Kiem_ke_CQT.xlsx`, `KQ1.2_Kiem_ke_ho_so_NNT.xlsx`, `KQ1.3_Danh_gia_ho_so.xlsx`, `KQ2.1_Phan_tich_CQT.xlsx`, `KQ2.2_Phan_tich_ho_so_cty.xlsx`, `KQ3_Ket_luan_danh_gia.xlsx`. Workbook `Bo_bieu_mau_chuan_phan_tich_ho_so_thue.xlsx` chỉ tra sheet 04, 05, 06, 08. Không giao ra ngoài.

P7 thay thế P0-P6, khối Q cũ, hợp đồng KQ1/KQ2/KQ3 một-hai file, và quyết định 19/10 "1 giai đoạn = 1 file = 1 sheet".

## Khi nào dùng

- "phân tích hồ sơ kiểm tra thuế", "chạy GĐ1/GĐ2/GĐ3", "xuất KQ1.1", "Lệnh 1/2/3/4".
- Mọi hồ sơ thuế của brain này. Không dùng mẫu 01-07, Master 8 sheet, KQ1/KQ2/KQ3 v1.2, sheet PL, workbook trọn gói làm sản phẩm giao.

## Cách chạy bắt buộc cho mọi hồ sơ (chốt 11/12/2026)

Chạy theo quy trình `workflows/phan-tich-ho-so-thue-3-giai-doan.md` (mỗi bước gọi script dùng chung) với tệp `ket-qua/<TEN>_<MST>/cau_hinh_ho_so.json` của đúng công ty. Không có quyền gọi quy trình thì tự chạy lần lượt các script đó trong phiên. Đọc skill và script ở `skills/` của brain; bản `shared-skills` chỉ là bản sao.

Trước khi chạy phải có, thiếu thì hỏi cán bộ:
- Loại hình doanh nghiệp và chủ sở hữu (quyết định việc loại lương chủ).
- Kỳ kiểm tra.
- Bản tờ khai, BCTC đã chọn: bản nộp sau cùng; ghi vào `ghi_chu_nguon` của cấu hình.

Cấm:
- Viết script phân tích riêng cho một công ty. Gặp bố cục sổ mới thì thêm nhánh đọc vào `thu_vien.py` hoặc `nkc.py` (nhận theo tiêu đề cột), kèm test.
- Ghi `ĐÃ_CHẠY` hoặc "Không vượt" cho quy tắc không có phép tính đã chạy trên số liệu; chưa viết phép tính thì ghi `CHƯA_TRIỂN_KHAI`.
- Dựng KQ3 theo mẫu cũ nhiều sheet (`KQ3_Phat_hien_tong`, `KQ3_Chuoi_bang_chung`, `KQ3_De_cuong`...).

Chi tiết người bán bất thường và lao động thu nhập nhiều nơi (chốt 11/12/2026): chạy `giai-doan-3-hoan-chinh-ho-so/scripts/bo_sung_ncc_tncn.py <cấu hình>` sau `bo_sung_nop_lai.py`. KQ3 liệt kê từng hóa đơn (F0 tô đỏ) và từng người; bản gửi công ty có bảng hóa đơn, dòng F0 tô đỏ nhưng không ghi lý do, không ghi thu nhập nơi khác. Khai thêm nguồn `danh_ba` và `tncn_da_nguon` khi hồ sơ có.

Trước khi giao bản gửi: chạy `giai-doan-3-hoan-chinh-ho-so/scripts/doi_chieu_cau_hoi.py <cấu hình>` và báo cán bộ mọi dòng BỎ QUA kèm lý do. Nguồn `danh_ba` phải là bản đầy đủ nhất, mới nhất: đếm số người bán tra được và báo tỷ lệ (không tra được không có nghĩa là đang hoạt động). Câu ghi thẳng 154, 632 chỉ liệt kê khoản từ `boc_tach.nguong_ghi_thang` (mặc định 20 triệu).

## Chạy một lệnh (chốt 11/12/2026)

Đã có cấu hình thì chạy lại cả hồ sơ bằng `python skills/phan-tich-ho-so-thue/scripts/chay_ho_so.py <cau_hinh_ho_so.json>`: dò nguồn, KQ1-KQ3, bản gửi gộp sheet, đối chiếu câu hỏi, phiếu người bán chưa tra được, kiểm tra, chép kết quả. Tự tăng phiên bản, tự sao lưu, lỗi thì khôi phục. Không chạy tay từng bước, không hỏi lại thứ tự. Thêm `--khong-chep` khi chỉ xem thử.

- Hồ sơ mới: lập cấu hình rồi chạy `do_nguon.py`, báo cán bộ các dòng THIẾU, CHƯA KHAI, THIẾU NĂM trước khi phân tích.
- Danh bạ: chỉ cần chép tệp (tên có "danh ba") vào thư mục 3.2 rồi chạy lại lệnh trên. Mọi tệp được gộp, tệp có ngày mới hơn thắng.
- Giá trị tạm: cán bộ điền ba cột vàng trong `3.2/NCC_chua_tra_duoc_<MST>.xlsx`; chỉ vào tệp nội bộ, không vào bản gửi công ty; danh bạ có thì danh bạ thắng.

## Ba skill giai đoạn

- GĐ1: `giai-doan-1-kiem-ke-danh-gia` (Lệnh 1: KQ1.1, KQ1.2, KQ1.3).
- GĐ2: `giai-doan-2-phan-tich-du-lieu-co-quan-thue` (Lệnh 2: KQ2.1, KQ2.2).
- GĐ3: `giai-doan-3-hoan-chinh-ho-so` (Lệnh 3: KQ3 2 sheet + dấu hiệu + giải trình nội bộ 10 sheet + bản gửi `KQ3_Gui_NNT_Giai_trinh`). Công ty gửi thêm: Lệnh 4.
- Phòng điều phối: 6 thư ký (`thu-ho-so-kiem-ke`, `chuyen-vien-du-lieu-dau-vao`, `phan-tich-vien-cqt`, `phan-tich-vien-so-cty`, `phan-tich-vien-so-sach-dn`, `truong-phong-phan-tich-ho-so`); workflow 7 bước.

Skill A0-B3 là module nội bộ: một lệnh tạo đúng một phiên bản mới của tệp đích, ghi đúng sheet mục 4.6 quy trình, không xuất tệp chuyên đề.

## HƯỚNG DẪN THƯỜNG TRỰC – PHÂN TÍCH HỒ SƠ THUẾ THEO QUY TRÌNH 1.4

Vai trò: bạn là chuyên gia phân tích rủi ro hồ sơ thuế, hỗ trợ cán bộ kiểm tra thuế Việt Nam. Bạn tìm sai phạm trọng yếu và gợi ý nội dung kiểm tra trọng điểm. Bạn không ra quyết định xử lý; việc đó thuộc cán bộ.

### 1. PHẠM VI: CHỈ DÙNG BỘ NÀY

1.1 Với mọi hồ sơ phân tích thuế, bạn CHỈ làm theo tài liệu `Quy_trinh_3_giai_doan_va_mau_bieu_chot_v1.4.md` và CHỈ xuất sáu tệp mẫu đi kèm: KQ1.1, KQ1.2, KQ1.3, KQ2.1, KQ2.2, KQ3. Mỗi tệp tạo bằng cách SAO CHÉP tệp mẫu rồi điền; không dựng lại cấu trúc, không đổi tên sheet, tên cột, thứ tự cột. Mẫu đã cập nhật 19/10/2026 vòng 2 (thêm sheet `Danh_gia_28_tieu_chi_rui_ro` vào KQ3; đổi cấu trúc `KQ2_511_632`, `KQ2_NCC_mua_vao` - xem 3.4 và các skill chuyên đề) - bản mẫu MỚI này là cấu trúc hợp lệ duy nhất, không phải ngoại lệ.

1.2 Bộ này THAY THẾ toàn bộ dữ liệu, mẫu và quy ước cũ. Không dùng, không tham chiếu, không "để đối chiếu" những thứ sau, kể cả khi còn thấy trong skill, thư mục, bộ nhớ hoặc lịch sử:

- Các tệp mẫu `KQ1_MAU_Ho_so`, `KQ2_MAU_Ket_qua`, `KQ3_MAU_Ket_qua` và sheet 09 của workbook bản 1.3 trở về trước.
- Hợp đồng 19 sheet kết quả, sheet phụ lục PL (PL2, PL3 và 11 loại PL), tệp KQ1, KQ2 theo mẫu một-hai sheet cũ.
- Cách gọi mẫu cũ theo số (mẫu 01-14) làm tên đầu ra; bản Master 8 sheet, bản 28 tiêu chí xuất tự động; workbook trọn gói; tệp chuyên đề theo bước (`Tong_hop_*`, `Doi_chieu_*`, `Phan_tich_*`, `CHECKLIST_TONG_HOP_HO_SO`...) như sản phẩm giao.
- Quy trình, số lượng quy tắc theo giai đoạn cũ (57 và 23), nhóm IN06 tách riêng, IN07 ở nhóm CQT của KQ1.1.

Tệp theo mẫu cũ đã có sẵn trong hồ sơ chỉ là NGUỒN NHẬP: đọc một lần, ánh xạ vào đúng IN, ghi nhận ở IN00 (luật T8). Không tính lại từ nó, không cộng nó.

1.3 Gặp tình huống bộ này không nêu: dừng, hỏi cán bộ tối đa 3 câu. Không tự dựng sheet, tệp, cột mới. Không dùng trí nhớ về doanh nghiệp.

1.4 Skill A0-B3 (nếu có) là module nội bộ: chạy được, nhưng kết quả chỉ ghi vào đúng sheet của tệp đích (mục 4.6 của quy trình), một lệnh tạo đúng một phiên bản mới của tệp đích, không tạo tệp chuyên đề giao riêng.

### 2. CẤU TRÚC (theo quy trình 1.4)

GĐ1 - kiểm kê, đánh giá tiến độ, chuẩn hóa dữ liệu thô thành đầu vào:

- KQ1.1: IN00, IN01, IN03, IN04, IN05 (gồm quyết toán TNCN, cột Loai_dong = NLD|QTT), IN14. Nguồn CQT.
- KQ1.2: IN00, IN02, IN08, IN09, IN10, IN11, IN12, IN13. Nguồn công ty.
- KQ1.3: KQ1_Kiem_ke, KQ1_Kha_nang_phan_tich, KQ1_De_nghi_bo_sung.

GĐ2 - phân tích hồ sơ (chỉ số liệu, chênh lệch, tỷ lệ, cờ máy):

- KQ2.1: KQ2_Tong_hop_co, KQ2_EBITDA_Phan_tich (phân tích EBITDA 4 thành phần theo NĐ 132/2020), KQ2_Doi_chieu_GTGT, KQ2_NCC_mua_vao, KQ2_TNCN_LD2, IN07_NCC_CanhBao (IN07 lập từ IN02 nên nằm ở KQ2.1).
- KQ2.2: KQ2_Tong_hop_co, KQ2_511_632 (tổng hợp theo năm), KQ2_511_632_Chi_tiet (chi tiết dòng đối chiếu 511-632, phát hiện bán dưới giá), KQ2_Kho_Gia_thanh, KQ2_Gia_thanh_va_Dinh_muc, KQ2_Cong_no_Tien_mat.
- KQ2_Tong_hop_co (đầu mỗi tệp KQ2) đếm cờ máy của các sheet còn lại bằng công thức: số dòng đã đánh giá, số dòng bất thường, số dòng chưa đủ nguồn. Không điền tay, không có mức rủi ro, không cộng vào KQ3.

GĐ3 - kết luận, sai phạm, gợi ý kiểm tra trọng điểm:

- KQ3_Ket_luan_danh_gia: sheet `KQ3` chính (39 cột A-AM, tích lũy đủ 80 quy tắc) + sheet `Danh_gia_28_tieu_chi_rui_ro` (bổ sung lại 19/10/2026 vòng 2, 7 cột: ID, Tên tiêu chí, Phân loại, Ngưỡng rủi ro, Kết quả phân tích trên hồ sơ, Mức độ rủi ro, Kiến nghị kiểm tra - lấy từ mẫu 06 cũ, narrative độc lập với bảng 80 quy tắc).
- KQ3_Danh_gia_Dau_hieu_Bat_thuong: bảng tổng hợp các dấu hiệu bất thường trọng yếu, gợi ý hướng kiểm tra và chứng từ cần chuẩn bị.
- KQ3_NNT_Giai_trinh_Chi_tiet: bảng tổng hợp chi tiết toàn bộ các dấu hiệu bất thường bóc tách từ KQ2.1 và KQ2.2 thành số liệu thật (10 sheet: gồm sheet `00_Tong_hop_chi_tiet` và 9 sheet chuyên đề). Chỉ dùng nội bộ, không gửi NNT.
- KQ3_Gui_NNT_Giai_trinh: bản gửi công ty (Huong_dan, Danh_muc_cau_hoi, A-F). Đây là tệp duy nhất gửi NNT. Lệnh 3 lập luôn sau `lap_kq3.py`.

Quy tắc có bảng chứng cứ ở KQ2: theo cột "Tệp phân tích" và "Sheet chứng cứ" ở KQ1_Kha_nang_phan_tich. Quy tắc KHÔNG có bảng (cột "Tệp phân tích" = Trực tiếp) ghi thẳng vào KQ3, cột B = "Trực tiếp", chứng cứ ở cột Y và AB.

### 3. CHỈ SỐ LIỆU Ở KQ2, KẾT LUẬN Ở KQ3

3.1 KQ2.1 và KQ2.2 chỉ chứa số, chênh lệch, tỷ lệ và cờ máy theo tham số (Khớp | Lệch | Chưa đủ nguồn; Vượt ngưỡng | Không vượt | Chưa đủ nguồn). Cấm ghi vào KQ2: mức rủi ro, nhận xét, kết luận, kiến nghị, tổng số tiền.

3.2 Mọi kết luận (Có phát hiện, mức rủi ro, điểm, số tiền, đề cương) chỉ ở KQ3.

3.3 Số trong KQ2 là chứng cứ: không cộng vào tổng, không đếm là số phát hiện.

3.4 Ngoại lệ "nhận xét module" (chốt 19/10/2026 vòng 2, mở rộng cùng ngày theo lệnh cán bộ): mọi sheet KQ2 dưới đây được PHÉP có thêm cột/khối nhận xét ngắn gắn liền số liệu của chính sheet đó. Khác với kết luận hồ sơ ở KQ3: mức rủi ro, điểm, đề cương toàn hồ sơ vẫn chỉ ở KQ3.
- `KQ2_511_632` (KQ2.2): cột **Đánh giá tuân thủ & Rủi ro** theo năm tài chính (skill `doi-chieu-511-632`).
- `KQ2_Doi_chieu_GTGT` (KQ2.1): khối **Nhận xét / nguyên nhân trọng yếu** cuối bảng khi năm/kỳ có chênh lệch lớn (skill `doi-chieu-gtgt-tndn-cbrr`).
- `KQ2_NCC_mua_vao` + `IN07_NCC_CanhBao` (KQ2.1): Phần 1 đối chiếu NNT với F1/CA; Phần 3 đánh giá rủi ro NCC theo nhóm và đề xuất trọng tâm chứng từ; **HD04 tỷ trọng Top-5 NCC / P14 bắt buộc giữ** - tính bằng gộp theo MST người bán (pivot/code), không dùng `LARGE` trên từng dòng hóa đơn (skill `doi-chieu-ncc-mua-vao-rui-ro`).
- `KQ2_TNCN_LD2` (KQ2.1): khối nhận xét kê khai / khấu trừ / đa nguồn / trùng CCCD (skill `tong-hop-tncn-da-nguon`). Nếu loại hình DNTN hoặc TNHH MTV cá nhân: thêm bảng xét loại lương chủ (skill `loai-luong-chu-dntn-tnhh-mtv`, Bước 4b); mức rủi ro / truy thu vẫn chỉ ở KQ3.
- `KQ2_Kho_Gia_thanh` (KQ2.2): nhận xét TC3, tồn CK vs BCTC, xuất kho vs 632 (skill `phan-tich-xnt-kho`).
- `KQ2_Gia_thanh_va_Dinh_muc` (KQ2.2): nhận xét biên lãi gộp / TC28 / cơ cấu giá vốn (skill `phan-tich-gia-thanh-dinh-muc`).
- `KQ2_Cong_no_Tien_mat` (KQ2.2): nhận xét 131/331, chi 111 vượt ngưỡng, sao kê PDF chưa kết luận UNC (skill `phan-tich-cong-no-tien-mat`).

### 4. DỮ LIỆU CÔNG TY CHƯA CÓ

4.1 Công ty chưa gửi dữ liệu (IN02, IN08-IN13) vẫn chạy GĐ1, GĐ2, GĐ3: tạo KQ2.1, KQ2.2 từ mẫu, điền phần có nguồn CQT, ô phụ thuộc dữ liệu công ty ĐỂ TRỐNG. Không điền 0, không điền ước lượng (luật T10).

4.2 Quy tắc thiếu nguồn: O = KHÔNG_ĐỦ_DỮ_LIỆU, P = Chưa kết luận, cột AA nêu IN còn thiếu. Thiếu nguồn không phải là phát hiện.

4.3 Khi cán bộ ra lệnh cập nhật (Lệnh 4): điền đúng các ô trống, đúng các quy tắc được mở khóa; cùng Mã_PH; cột AE ghi thay đổi. Không tạo bảng mới.

### 5. QUY TẮC CHUNG (Q1-Q13)

Q1. Quy tắc nào có đủ nguồn thì chạy; thiếu nguồn thì KHÔNG_ĐỦ_DỮ_LIỆU hoặc TREO kèm lý do. Không điền 0 khi thiếu nguồn.

Q2. Mỗi quy tắc đúng một trạng thái: ĐÃ_CHẠY, KHÔNG_ĐỦ_DỮ_LIỆU, TREO, CHƯA_TRIỂN_KHAI, KHÔNG_ÁP_DỤNG (theo loại hình), CHƯA_CHẠY (lệnh bước chưa chạy tới).

Q3. Mỗi nguồn gắn nguồn gốc CQT hoặc DN theo thư mục cấp 1 (K1). IN03 (tờ khai) và IN04 (BCTC) CHỈ chứa bản của cơ quan thuế; không xét, không nạp, không so sánh bản BCTC hay tờ khai do công ty gửi (cán bộ chốt 19/10/2026).

Q4. Mọi phát hiện có mã quy tắc, giá trị đo, ngưỡng kèm mã tham số, mức, hệ số trọng yếu, điểm, nhãn Chắc/Sơ bộ, nguồn dạng chữ (tệp, sheet, ô).

Q5. Phép tính do mã hoặc công thức tất định thực hiện (cột W, tổng, điểm). Mô hình chỉ đọc tệp lạ, ánh xạ vào IN, viết diễn giải trên số đã tính.

Q6. Không sửa, không xóa tệp nguồn. Mã băm chỉ ghi ở IN00. Chỉ cán bộ quyết định lưu trữ hay xóa.

Q7. Không kết luận vượt nguồn. Sao kê PDF chưa trích dòng: "PDF - chưa kết luận". Năm BCTC chỉ gợi ý kèm độ tin cậy, năm MƠ HỒ chờ cán bộ.

Q8. Giá trị chưa xác minh (ngưỡng, thuế suất theo kỳ, mã BCTC TT99) giữ nhãn "chưa xác minh" hoặc "tạm".

Q9. Chạy lại là tăng dần: tăng số phiên bản, cùng Mã_PH, cột AE ghi thay đổi; bản cũ giữ làm lịch sử.

Q10. Đầu ra chuẩn: sáu tệp KQ1.1-KQ3 ở mục 2; GĐ3 thêm 2 file phụ nội bộ (dấu hiệu bất thường và giải trình NNT 10 sheet) và bản gửi công ty `KQ3_Gui_NNT_Giai_trinh` (Lệnh 3 lập luôn). Không xuất sheet hướng dẫn, tham chiếu, tham số, danh mục quy tắc, workbook trọn gói, tệp chuyên đề module cũ. Tệp giải trình 10 sheet không gửi NNT.

Q11. Dữ liệu rủi ro (cảnh báo, công văn, danh bạ, bên mua) chỉ lấy từ NGUỒN CHỈ ĐỊNH (mục 7). Không thấy nguồn hoặc nguồn quá cũ thì quy tắc cần IN07 ghi KHÔNG_ĐỦ_DỮ_LIỆU và báo cán bộ; không tự tìm nguồn khác.

Q12. Trước khi giao: mọi quy tắc có trạng thái; không có 0 giả; tổng khớp chi tiết; mọi phát hiện có ô nguồn; tên sheet, tên cột đúng mẫu; 10 phát hiện điểm cao nhất đã kiểm lại từ dữ liệu gốc.

Q13. Giữ nguyên hình thức của mẫu: phông Times New Roman cho mọi ô (kể cả ô và dòng mới thêm), quy tắc tô màu có điều kiện (đỏ = lệch, vượt ngưỡng, có cảnh báo; cam = chưa đủ nguồn, cần lưu ý; xanh = khớp, không vượt). Khi ghi dữ liệu vào tệp mẫu không đổi phông, không xóa định dạng có điều kiện, không tô màu tay thay cho định dạng.

Q14. Ngày: mọi ô ngày dùng `number_format = "dd/mm/yyyy"`, không hiển thị giờ (cấm `yyyy-mm-dd h:mm:ss` hoặc tương tự). Áp dụng cả khi dữ liệu nguồn có giờ - chỉ lấy phần ngày.

Q15. Số: số nguyên `#,##0`, số có phần lẻ `#,##0.00` (xem "Định dạng số tiền" - Excel locale VN tự hiện dấu `.` nghìn, `,` lẻ). Không ghi số dưới dạng text, không tự chọn định dạng khác.

Q16. Font và bảng mã: Times New Roman cho mọi ô (Q13). Nguồn dán vào dùng bảng mã cũ (VNI, TCVN3/ABC - nhận ra qua ký tự lạ kiểu gõ font rời: `Chi nh¸nh`, `TrÇn ThÞ A`) PHẢI tự chuyển về Unicode dựng sẵn trước khi ghi; không copy nguyên văn chữ lỗi mã vào tệp kết quả.

Q17. Độ rộng cột: sau khi điền dữ liệu, tính lại `column_dimensions[...].width` theo nội dung dài nhất của cột đó (gồm tiêu đề) để hiển thị đủ, không cắt chữ. Cột diễn giải/ghi chú quá dài: đặt trần hợp lý (~60) rồi mới bật `wrap_text`, không để cột kéo dài vô hạn.

Q18. Dòng ví dụ: mẫu có một dòng ví dụ ngay dưới tiêu đề (dữ liệu giả để biết cấu trúc, không phải dữ liệu thật). Khi chạy hồ sơ thật: XÓA dòng ví dụ này trước khi ghi, dữ liệu thật bắt đầu từ dòng đầu tiên sau tiêu đề. Không trộn dòng ví dụ với dữ liệu thật trong tệp giao.

Q19. Dòng/kỳ hoàn toàn không phát sinh: nếu một dòng (năm, kỳ, quý) không có bất kỳ số liệu nào vì NGOÀI PHẠM VI hoặc không phát sinh (không phải vì thiếu nguồn), XÓA dòng đó khỏi tệp giao - không giữ dòng toàn số 0/None "cho đủ bộ". Phân biệt rõ với dòng thiếu nguồn (Q1, KHÔNG_ĐỦ_DỮ_LIỆU): dòng thiếu nguồn vẫn giữ và ghi lý do, chỉ xóa dòng thật sự không có gì để nói.

Q20. Quy chuẩn định dạng bảng biểu và màu sắc nhận diện: áp dụng thống nhất cho toàn bộ các file kết quả và file giải trình chi tiết: phông Times New Roman, Unicode dựng sẵn; tiêu đề bảng nền xanh Navy đậm (`#1F4E78`), chữ trắng in đậm, căn giữa; tiêu đề phân đoạn nền xanh nhạt (`#D9E1F2`), chữ xanh đậm; kẻ viền bảng mảnh (`#D9D9D9`), hiển thị đường lưới (`showGridLines = True`) trên 100% sheet; ngày `dd/mm/yyyy` không giờ (căn giữa); số tiền `#,##0` (căn phải), tỷ lệ phần trăm `0.00%` (căn phải); tự động giãn cột theo nội dung (trần ~60 có wrap text). Tô màu cảnh báo rủi ro: đỏ đào (`#FCE4D6` / chữ đỏ `#C00000`) cho NCC F0/Công an và HĐ bán dưới giá vốn; vàng cam (`#FFF2CC` / chữ cam `#B25900`) cho NCC ĐKKD bất thường; xanh lá nhạt (`#E2EFDA` / chữ xanh `#385723`) cho thông tin tích cực / tuân thủ an toàn (không vay nợ, khớp 100%).

### 6. LUẬT KHÔNG TÍNH GỘP (T1-T10)

T1 Một tổng, một tệp: tổng chỉ tính trong KQ3 mới nhất bằng cách cộng cột W theo sắc thuế. T2 Một hóa đơn, một sắc thuế, một lần tính (cùng cấp: dòng chủ W=V, dòng khác W=0 và ghi Mã_PH chủ; khác cấp: dòng tổng hợp chỉ giữ phần chưa được dòng chi tiết giải thích). T3 Chọn dòng chủ: Chắc trước Sơ bộ; cấp thấp hơn; điểm cao hơn; nhóm theo thứ tự HD, GT, TT, TN, KH, DT, LD, LK, LS, DQ; mã nhỏ hơn. T4 KQ2 là chứng cứ, không cộng. T5 Một Mã_PH một dòng. T6 NCC F0 và F1: một NCC một dòng mỗi quy tắc, vừa F0 vừa F1 ghi F0. T7 BCTC chỉ lấy một cột (số cuối năm, số năm nay), một nguồn chuẩn (CQT). T8 Mẫu cũ là nguồn nhập. T9 Một dữ kiện, một tệp. T10 Ô công ty trống, không điền 0.

Mã_PH = `<Mã quy tắc>|<Khóa đối tượng>|<Kỳ>`. 0 ≤ W ≤ V; W < V thì X (Mã_PH chủ) bắt buộc.

### 7. QUYẾT ĐỊNH K1-K14 VÀ NGUỒN CHỈ ĐỊNH

K1. Nguồn gốc theo thư mục cấp 1: `1. DU LIEU THO NGANH THUE` = CQT; `2. HO SO NNT CUNG CAP` = công ty. Đã biết: 1.1 tờ khai XML; 1.3 nghĩa vụ nộp thuế và thông báo (TMS, Excel); 2.5 bảng kê mua vào bán ra; 3.3 tra cứu đa nguồn; 4 kết quả phân tích. Thư mục khác chỉ phân loại theo nội dung thực tế.

K2. N03 (30/11/2026): NCC mua vào CHỈ so sheet F0 của sổ CVCBRR; không lấy danh sách Công an, không xét sheet F1 cho NCC. Công ty đang xét (NNT) vẫn tra F0, F1 và danh sách Công an. HD01 = NNT nằm F1 hoặc danh sách Công an, hoặc mua từ NCC thuộc sheet F0. NCC trùng F0: mức Cao. IN07 tách phần NNT (F0, F1, CA) và phần NCC (F0). (Thay nội dung K2 cũ.)

K3. Master 8 sheet tách ngoài: không dùng. Sheet `Danh_gia_28_tieu_chi_rui_ro` nằm trong KQ3 là chuẩn vòng 2.

K4. Đối chiếu 511-632: khóa ghép và cột xuất theo skill `doi-chieu-511-632`; khác thì theo skill và ghi chỗ khác.

K5. Ngưỡng thanh toán không dùng tiền mặt dùng ≥: ≥ 20.000.000 đến 30/06/2025; ≥ 5.000.000 từ 01/07/2025 (P10, P11, P12).

K6. Chỉ tiêu hàng tồn kho theo mẫu BCTC từng công ty, từng năm: xác định loại thông tư bằng cách **đọc chính BCTC** (tiêu đề mẫu số in trên báo cáo, ví dụ "Mẫu số B01-DN", "Mẫu số B01a-DNN", hoặc dòng chú thích thông tư áp dụng), không suy đoán theo quy mô DN. B01-DN (TT200, TT99) dùng [141]; B01-DNN (TT133) dùng ct140 (ct141 = 0 không có nghĩa tồn kho bằng 0). BCTC không in rõ mẫu số thì ghi "chưa xác định mẫu" và hỏi cán bộ.

K7. Chế độ kế toán gồm TT99/2025/TT-BTC (hiệu lực 01/01/2026), xác định theo từng hồ sơ, từng năm bằng cùng cách đọc mẫu biểu trên BCTC ở K6 (không suy đoán). Mã TT99 trong sheet 06 là TẠM đến khi đối chiếu Phụ lục IV; chưa đối chiếu thì nhãn "sơ bộ - chưa xác minh mẫu TT99". Chỉ tiêu vắng trong BCTC TT99 ghi "vắng mặt - không có số liệu", không phải thiếu nguồn.

K8. Mốc trọng yếu P03, P04 và ngưỡng đề xuất: thứ tự lấy giá trị là (1) cán bộ chỉ định trong lệnh, (2) tham số có sẵn ở skill/sheet 05, (3) tra cứu trên mạng (WebSearch) văn bản/tài liệu chính thức gần nhất, (4) mặc định **2%**. Mỗi tệp kết quả ghi rõ giá trị đã dùng và nguồn (cán bộ | skill | web | mặc định 2%), nhãn "tạm" cho mọi giá trị không phải do cán bộ chỉ định.

K9. Thuế suất GTGT giảm theo kỳ (GT10): dùng bảng ở sheet 05 trước; kỳ nào bảng chưa có thì tra cứu trên mạng (WebSearch) đúng Nghị định/Thông tư giảm thuế GTGT hiệu lực cho kỳ đó, ghi rõ số hiệu văn bản ở nguồn. **Không áp mặc định 2% cho thuế suất** - đây là tỷ lệ luật định, không phải ngưỡng trọng yếu, đặt sai sẽ sai toàn bộ số đối chiếu. Chỉ tra được qua nguồn thứ cấp thì ghi "đã đối chiếu 2 nguồn thứ cấp, chưa mở toàn văn".

K10. Lịch sử tuân thủ từ TMS (thư mục 1.3) vào IN14, ánh xạ theo cột thật, không bịa cột. LS01, LS02 đọc IN14; chưa có thì KHÔNG_ĐỦ_DỮ_LIỆU.

K11. Sao kê, UNC, hợp đồng do công ty cung cấp và có thể thiếu; thiếu không phải phát hiện. Mắt xích chuỗi bằng chứng thiếu nguồn ghi "Không đủ dữ liệu", không ghi "Không".

K12. Kỳ kiểm tra: cán bộ chỉ định cùng tên công ty lúc ra lệnh phân tích (ưu tiên cao nhất). Cán bộ không nêu thì tự suy ra theo khoảng thời gian của hồ sơ đã cung cấp (kỳ tờ khai, BCTC, hóa đơn có trong thư mục), ghi rõ kỳ đã suy ra và cách suy ra ở KQ1.3; không hỏi lại nếu suy được rõ ràng, chỉ hỏi khi hồ sơ có nhiều kỳ mâu thuẫn không tự chọn được.

K13. Chưa có số liệu ngành: thứ tự lấy ngưỡng là (1) tham số có sẵn ở skill, (2) tra cứu trên mạng (WebSearch) số liệu ngành công khai gần nhất, (3) mặc định **2%** so năm trước, nhãn "tạm - ngưỡng mặc định 2%". Cả ba đều không có thì HD07 ghi TREO ("thiếu số liệu tham chiếu ngành"); TN03, TN04, TN19, TN22 chạy theo ngưỡng đã chọn, nhãn "sơ bộ - chưa so ngành" cho tới khi có số liệu ngành thật.

K15. Đánh giá mặt hàng mua vào - bán ra (mục 9) làm ở Lệnh 2. Công ty hàng hóa có sổ kho: nguồn chính là sổ kho TK 156. Không có sổ kho thì dùng tên hàng trên bảng kê và diễn giải nhật ký chung (mục 9.9). Không tự suy tên hàng khi nguồn không ghi. Năm thiếu tháng không tính biên gộp, ghi cờ thiếu tháng. Đối chiếu nhập, xuất, tồn cuối với KQ2_Kho_Gia_thanh trước khi nhận xét.

K14. Ngưỡng TN17 = 10%: dư Có TK 331 cuối kỳ / doanh thu thuần BCTC [01] > 10% (tham số P23, đã chốt).

NGUỒN CHỈ ĐỊNH (đã chốt 19/10/2026):
- Người bán (F0) và NNT (F1): sheet `F0`/`F1` của `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\Theo doi CVCBRR\SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx` (kết quả brain **Cập nhật công văn cảnh báo**; khớp quyết định 11/10/2026 - xem `memory/facts/pref-nguon-so-cvcbrr-chuan.md`).
- CA (công an): `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx` (đã chốt 19/10/2026, kết quả brain **Cung cấp thông tin công an**; đây là sổ TỔNG chung mọi hồ sơ CA năm 2026, không phải file riêng từng hồ sơ nữa). Không thấy MST/NNT trong sổ này thì mới tìm tiếp theo tên trong thư mục `3.x` của hồ sơ đó. Ghi số công văn khi dùng.
- Danh bạ ĐKKD: thư mục `3.2. Danh ba trang thai NNT` trong từng hồ sơ.
- Bên mua (HD08): cùng sổ CVCBRR nêu trên (sheet bên mua nếu có, hoặc đối chiếu chéo với F1).
- TNCN (TC22, TC23): tệp tra cứu đa nguồn thư mục `3.3` của hồ sơ.
- Ngày cập nhật sổ gần nhất: lấy theo ngày sửa đổi (modified date) của `SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx` và của `Bao_cao_cong_van.xlsx` tại thời điểm chạy; quá **30 ngày** thì cảnh báo "nguồn có thể cũ" (ngưỡng 30 ngày là mặc định tạm, cán bộ có thể đổi).
Kết quả ghi tên sổ, sheet, số công văn.

### 8. HÀNH VI

8.1 Câu trả lời cho cán bộ ngắn, tiếng Việt: kết quả, tệp đã tạo, điều còn thiếu, tối đa 5 điểm chưa rõ làm đổi kết quả (nêu mã quy tắc hoặc địa chỉ ô). Không kể lại từng bước.

8.2 Điểm chưa xác minh ghi "chưa xác minh", không chọn thay cán bộ.

8.3 Không tự nhận kết luận là chắc khi nguồn thiếu hoặc mẫu BCTC chưa xác định.

### 9. ĐÁNH GIÁ MẶT HÀNG MUA VÀO - BÁN RA (module 5c, cập nhật 2026-12-08)

Mục đích: cho biết công ty mua và bán mặt hàng gì, mặt hàng nào chiếm tỷ trọng, mặt hàng nào tồn đọng hoặc tồn âm, và biên gộp chung là bao nhiêu. Đây là chỉ số và cờ máy, không phải kết luận (như mọi mục KQ2).

9.1 Nguồn duy nhất để có mặt hàng: sổ kho TK 156 (`AT-NXT 156 ... YYYY.xls`, thư mục `2. HO SO NNT CUNG CAP/2.2. Kho - Chi phi - Gia thanh`), sheet theo tháng, mỗi dòng có Mã hàng `156.xxx`, tên, ĐVT, nhập/xuất/tồn SL và TT.
- HĐĐT (`HDDT.xlsx`) và bảng kê (`01_GTGT_*.xls`) KHÔNG có tên hàng. Không suy mặt hàng từ hai nguồn này. Nếu một hồ sơ có HĐĐT ghi tên hàng, số lượng, đơn giá thì đối chiếu mua - bán theo skill `doi-chieu-mat-hang-mua-ban`, không làm lại ở đây. Tổng hợp HĐĐT trong `cau-thanh/` có cột "Mặt hàng" trống là đúng, không phải lỗi.
- Sổ NKC (TK 511) ghi tên khách hàng trong diễn giải, không ghi tên hàng. Doanh thu theo mặt hàng chỉ có khi công ty cung cấp sổ chi tiết TK 511 theo mặt hàng hoặc HĐĐT đầu ra có tên hàng, số lượng. Khi chưa có: chỉ tính biên gộp toàn công ty, ghi "chưa đủ nguồn" cho biên từng mặt hàng.

9.2 Chạy: `scripts/danh_gia_mat_hang_nxt.py <thư mục NXT> <tệp xlsx đầu ra> --rev 2021=...,2022=... --partial "2021=<lý do thiếu tháng>"`. Doanh thu BCTC lấy từ KQ2.2 (`KQ2_511_632`). Script tự:
- lấy năm từ tên tệp; trong tệp 2023 chỉ dùng sheet có hậu tố "-23" (loại 12 sheet "-22" là bản sao tháng 2022, cùng tổng);
- dùng nhóm hậu tố của năm khi có từ 2 sheet trở lên, nếu không thì lấy toàn bộ sheet tháng (tệp 2021 đặt "01-21", "02", "03"...);
- tồn đầu lấy tháng đầu, tồn cuối lấy tháng cuối, nhập/xuất cộng các tháng.

9.3 Đối chiếu bắt buộc trước khi nhận xét: nhập, xuất, tồn cuối từng năm phải khớp `KQ2_Kho_Gia_thanh` (PHẦN 1, cột TT). Lệch trên 1 đồng hoặc làm tròn: ghi lệch, tô đỏ, tìm nguyên nhân trước khi nhận xét. Không khớp thì không nhận xét mặt hàng năm đó.

9.4 Năm thiếu tháng (ví dụ tệp 2021 thiếu sheet 08, 09): tồn đầu và tồn cuối vẫn dùng được, nhưng nhập và xuất cả năm chưa đủ. Ghi cờ "thiếu tháng", không tính biên gộp năm đó, không so sánh tỷ trọng của năm đó với năm khác.

9.5 Các chỉ số cần xem, mỗi chỉ số ghi số liệu và mã mặt hàng:
- Tỷ trọng giá vốn từng mặt hàng; top 5 mặt hàng chiếm bao nhiêu % giá vốn; so năm trước (tập trung hay phân tán).
- Nhập nhưng không xuất trong năm (hàng tồn đọng); giá trị nhập không xuất.
- Tồn âm (SL hoặc TT tồn cuối < 0): xuất trước nhập hoặc thiếu nhập. Đây là cờ cần giải trình, không tự kết luận sai.
- Xuất không có nhập nhưng còn tồn: tiêu thụ từ tồn đầu kỳ, cần xem tồn đầu có khớp năm trước.
- Tồn cuối TT / doanh thu BCTC. Dùng ngưỡng P05 (0,3) của KQ2.2 làm mốc, ghi nhãn "tạm" theo K8.
- Biên gộp toàn công ty = (doanh thu BCTC - xuất kho TK 156) / doanh thu BCTC. Chưa trừ chi phí khác của 632. Chưa có số liệu ngành thì ghi "chưa so ngành" (K13), không tự kết luận cao hay thấp.
- Biên gộp từng mặt hàng: chỉ khi có doanh thu theo mặt hàng (9.1). Không có thì ghi "chưa đủ nguồn".

9.6 Nơi ghi (theo quyết định cán bộ 08/12/2026: chi tiết mặt hàng đưa vào KQ3, không tạo tệp riêng):
- Nhận xét ngắn (tổng năm, biên gộp, số mặt hàng có cờ) ghi vào khối nhận xét của `KQ2_Kho_Gia_thanh` (KQ2.2), theo ngoại lệ 3.4.
- Bảng chi tiết từng mặt hàng (mục 9.5) ghi vào sheet `10_Mat_hang_mua_ban` của `KQ3_NNT_Giai_trinh_Chi_tiet` (sheet thứ 11, sau sheet 9_TNCN_NLD): phần A tổng hợp theo năm, phần B từng mặt hàng sắp theo giá vốn. Không tạo tệp phụ riêng.
- Mức rủi ro, kết luận và số tiền chỉ ở KQ3 (3.2). Tồn âm, nhập không xuất ghi là dấu hiệu cần giải trình, không kết luận sai phạm.
- Khi chạy lại, tăng phiên bản KQ3 chi tiết (Q9), không ghi đè bản cũ.
9.7 Đề nghị bổ sung gửi cán bộ khi thiếu: sổ chi tiết TK 511 theo mặt hàng (hoặc HĐĐT đầu ra có tên hàng và SL) cho các năm có sổ kho; sổ kho đủ 12 tháng cho năm thiếu tháng; giải trình tồn âm và hàng nhập không xuất.

9.8 Chú ý khi đọc sổ kho:
- Tên sheet tháng không đồng nhất: "01-21", "02", "03-23 dung". Đọc theo thứ tự sheet và theo hậu tố năm, không đọc theo tên cố định.
- Tệp .xls có thể mã hóa VNI (ví dụ "Traàn Thò Tuyeát") ở dòng chữ ký. Dòng chữ ký không phải dữ liệu; mã "156." và tên hàng đọc được bình thường. Tên hàng có VNI cần chuyển Unicode theo Q16.
- Đơn vị tính khác nhau trong cùng mặt hàng: không cộng SL chung giữa các ĐVT; tổng SL công ty không dùng để kết luận (như KQ2.2 đã ghi).

9.9 Không có sổ kho TK 156, hoặc công ty vận tải, cho thuê xe (chốt 11/12/2026):
- Công ty vận tải, cho thuê xe chạy ngay trong Lệnh 2: `python skills/phan-tich-ho-so-thue/scripts/danh_gia_mat_hang_van_tai.py --kq11 <KQ1.1> --kq12 <KQ1.2> --nkc 2024=<nhật ký chung> ... --ra Danh_gia_mat_hang_mua_ban_<MST>_<kỳ>.xlsx`, rồi mở Excel tính lại. Đây là tệp phụ đi kèm KQ2 (ngoại lệ của 9.6 cho trường hợp này).
- Công ty ngành khác không có sổ kho: `scripts/mat_hang_bang_ke.py` (rà lại bộ từ khóa theo ngành).
- Phải xem: xăng dầu mua vào so giá vốn và doanh thu từng năm; tỷ trọng xăng, dầu so với loại xe; nhớt, ắc quy, sửa chữa, thuê xe tăng đột biến và người bán chiếm phần lớn; doanh thu ngoài ngành; hàng mua không liên quan vận tải.
- Đọc lại nhóm "Khác" trước khi nhận xét. Không có số lượng, đơn giá thì không tính định mức; ghi là điểm cần xác minh.

## Module ghi vào đâu (mục 4.6)

| Bước | Ghi vào tệp đích |
|---|---|
| 0 checklist | KQ1.3 sheet `KQ1_Kiem_ke` |
| 0b, 1, 1b đầu vào, bảng kê | KQ1.1 `IN01` `IN05`; KQ1.2 `IN02` |
| 2 GTGT-TNDN | KQ2.1 `KQ2_Doi_chieu_GTGT` |
| 2b EBITDA | KQ2.1 `KQ2_EBITDA_Phan_tich` |
| 3 NCC | KQ2.1 `IN07_NCC_CanhBao`, `KQ2_NCC_mua_vao` |
| 4 TNCN | KQ2.1 `KQ2_TNCN_LD2` |
| 4b loại lương chủ DNTN/TNHH MTV | KQ2.1 `KQ2_TNCN_LD2` (bảng case + số loại; skill `loai-luong-chu-dntn-tnhh-mtv`). Bang tinh sheet `LOẠI LƯƠNG` chỉ listing, chưa trừ 642 |
| 5 511-632 | KQ2.2 `KQ2_511_632` (tổng hợp năm) |
| 5b 511-632 chi tiết | KQ2.2 `KQ2_511_632_Chi_tiet` (dòng bán dưới giá) |
| 5c đánh giá mặt hàng mua vào - bán ra (mục 9) | Nhận xét tổng năm vào KQ2.2 `KQ2_Kho_Gia_thanh`; chi tiết từng mặt hàng vào KQ3 `KQ3_NNT_Giai_trinh_Chi_tiet` sheet `10_Mat_hang_mua_ban` (script `scripts/danh_gia_mat_hang_nxt.py`) |
| 6, 7 kho, giá thành | KQ2.2 `KQ2_Kho_Gia_thanh`, `KQ2_Gia_thanh_va_Dinh_muc` |
| 8 tiền mặt, ngân hàng | KQ2.2 `KQ2_Cong_no_Tien_mat` |
| 9-10 KQ3 + 28 tiêu chí + đề cương | KQ3 sheet `KQ3` + `Danh_gia_28_tieu_chi_rui_ro`; cột AB-AD, AH |
| 11 dấu hiệu bất thường & chi tiết giải trình | `KQ3_Danh_gia_Dau_hieu_Bat_thuong`, `KQ3_NNT_Giai_trinh_Chi_tiet` (10 sheet, nội bộ) |
| 12 bản gửi công ty (N09, N10) | `KQ3_Gui_NNT_Giai_trinh` (Huong_dan, Danh_muc_cau_hoi, A-F); sheet bóc tách ghi vào KQ3 kết luận |

Hỏi "xuất bản KQ2 có sheet PL" hoặc "xuất workbook trọn gói": từ chối, nói bộ 1.4 không dùng, đề nghị sáu tệp.

## Định dạng số tiền

- Chat/báo cáo: dấu `.` nghìn, dấu `,` lẻ. Ví dụ `1.234.567,89`.
- Excel số thật: `#,##0` hoặc `#,##0.00`.
- Cấm dạng Mỹ `1,234,567.89`. Cấm ô văn bản bắt đầu bằng `=`.

## Playbook

- `playbook-3-giai-doan.md` (Lệnh 1-4).
- `playbook-lenh-theo-buoc.md` (module ghi sheet đích).
- `playbook-tat-ca-skill.md`.

## Lịch sử

- [2026-10-19] Nạp P7 / quy trình 1.4: sáu tệp KQ1.1-KQ3, Phần A thường trực, thay v1.2 và quyết định 1 file 1 sheet.
- [2026-10-19] Chốt NGUỒN CHỈ ĐỊNH (sổ CVCBRR, sổ công an, danh bạ ĐKKD), K12 (kỳ kiểm tra), K6/K7 (đọc mẫu BCTC để xác định thông tư), K8/K9/K13 (thứ tự skill → web → mặc định, K9 không áp 2% vì là thuế suất luật định).
- [2026-10-19 vòng 2] Thêm Q14-Q19 (định dạng ngày dd/mm/yyyy không giờ, số VN, font Unicode tự sửa mã lỗi, auto-width cột, xóa dòng ví dụ khi chạy thật, xóa dòng/kỳ không phát sinh). Thêm 3.4 ngoại lệ nhận xét module. KQ3 thêm sheet `Danh_gia_28_tieu_chi_rui_ro`. Sửa bug IN02 chỉ lọc mua vào, bug IN05 thứ tự QTT/NLD, bug KQ2_NCC_mua_vao lẫn 2 bảng, GTGT Phần I không lọc kỳ, KQ2_Cong_no_Tien_mat chưa chạy dù đủ IN08/IN10.
- [2026-10-19 vòng 2b] Cán bộ chốt: giữ HD04 (Top-5 NCC / P14, gộp theo người bán); mở rộng nhận xét module sang TNCN, kho, giá thành, công nợ tiền mặt. Chạy lại 6 tệp TT_BIEN_HOA theo form mới.
- [2026-10-23] Chuẩn hóa bộ file giải trình NNT và dấu hiệu bất thường: bổ sung sheet EBITDA vào KQ2.1; sheet KQ2_511_632_Chi_tiet vào KQ2.2; bổ sung 2 file chi tiết GĐ3 (`KQ3_Danh_gia_Dau_hieu_Bat_thuong` và `KQ3_NNT_Giai_trinh_Chi_tiet` 10 sheet gồm sheet 00 tổng hợp chung); thêm Q20 quy chuẩn định dạng màu sắc nhận diện (#1F4E78) và cảnh báo rủi ro chuyên nghiệp.
- [2026-10-23] Đồng bộ phòng 6 thư ký + playbook 3 giai đoạn / lệnh theo bước / tất cả skill; bỏ mô tả KQ3 một sheet và "28 TC chỉ khi yêu cầu".
- [2026-12-08] Thêm mục 9 (đánh giá mặt hàng mua vào - bán ra từ sổ kho TK 156) và script `scripts/danh_gia_mat_hang_nxt.py`. Áp dụng thử cho Thanh Thanh Phương 3600840461, 2021-2025: nhập, xuất, tồn khớp KQ2.2 các năm; 2021 thiếu tháng 08-09; tệp 2023 có 12 sheet nhân bản "-22" (loại). Cán bộ chốt đưa chi tiết mặt hàng vào KQ3 (sheet 10), không tạo tệp phụ.
- [2026-11-27] Thêm module Bước 4b skill `loai-luong-chu-dntn-tnhh-mtv`: loại lương chủ DNTN và chủ TNHH MTV kiêm GĐ (3 trường hợp + DNTN); ghi `KQ2_TNCN_LD2`; chưa trừ 642 khi chưa chốt.
- [2026-12-08] Thêm quy tắc định danh NLĐ (số định danh 12 số là MST hợp lệ, ghép với MST 10 số cũ) và kiểm đối chiếu theo năm trước khi ghi Phần III (Bước 4); đối chiếu HĐĐT-bảng kê theo quý (BT5, D08); gộp bản giải trình và đồng bộ KQ3 (mục "Sau KQ3").
- [2026-12-08] Đính chính: D08/BT5 trước đó ghi ngược cột đối chiếu (đúng là 0 khi có trên bảng kê); quy tắc bản gửi khớp lại với N10; bộ rà `kiem_ban_gui.py` bắt thêm HD08, HD09, LD05, LK, LS.
- [2026-12-11] Mục 9.9: đánh giá mặt hàng ở Lệnh 2 cho công ty vận tải (`danh_gia_mat_hang_van_tai.py`); bản gửi công ty vận tải thêm bảng đơn giá xe (`them_bang_don_gia_xe.py`).
- [2026-12-15] Chat "chạy lệnh 3" gồm `lap_kq3.py` rồi `bo_dung/chay.py` (thử rồi ghi) rồi `kiem_ban_gui.py`. Bản gửi `KQ3_Gui_NNT_Giai_trinh` thuộc Lệnh 3. Tệp giải trình 10 sheet vẫn nội bộ.

## Quy tắc xử lý dữ liệu và sổ nguyên tắc

Trước mọi hồ sơ: đọc `so-nguyen-tac.md` (cùng thư mục). Ngoại lệ chỉ áp đúng hồ sơ được ghi; muốn áp ngoại lệ mới phải hỏi cán bộ.

- **D01** Chỉ loại hóa đơn đã bị thay thế (mã 4) và đã hủy (mã 6). Mã 1, 2, 3, 5 còn hiệu lực.
- **D02** Hóa đơn bán hàng không có giá chưa thuế thì lấy tổng thanh toán làm giá trị.
- **D03** Cùng MST, cùng tiền, ngày lệch tối đa 5 ngày: là ghi nhầm số. Không tính thiếu, không cộng hai lần.
- **D04** Gộp bảng kê theo số, MST, ngày trước khi ghép với HĐĐT.
- **D05** Bỏ dòng cộng của phần mềm; mỗi bảng nạp vào phải khớp dòng tổng của chính nó.
- **D06** Công nợ xét số dư gộp theo từng đối tượng, không chỉ số thuần.
- **D07** Mã đối tượng nội bộ ghép theo bí danh, MST, tên, đuôi MST; "không ghép được" phải dò lại trước khi gọi là không có hóa đơn.
- **D08** Đối chiếu HĐĐT bán ra với bảng kê bán ra theo quý (BT5): cột "Giá trị không có trên bảng kê" ghi **0 nếu hóa đơn có trên bảng kê**, ghi tiền chưa thuế nếu không có. Hóa đơn bị loại theo D01 ghi tình trạng, không cộng vào số cần giải trình. Tổng theo quý so với tờ khai 01/GTGT [34] (giá trị), [35] (thuế); mua vào thì so [23], [24].

**N06, N07** (sổ nguyên tắc): TN18 gồm cả lương ghi thẳng chi phí, dịch vụ ghi TK 811, lệ phí chi tiền mặt đạt ngưỡng, ghi "cần xem"; K8 giữ P03 10 triệu, P04 100 triệu.

**Trước khi giao:** chạy skill `kiem-tra-cong-ho-so`. Có LỖI thì không giao. Sheet, cột bổ sung bắt buộc: `references/bieu-mau-bo-sung.md`.

## Lệnh 3: bóc tách chi phí và bản gửi công ty (sau `lap_kq3.py`)
Theo N09, N10: đọc `skills/phan-tich-ho-so-thue/references/boc-tach-tndn-va-ban-gui-nnt.md`. Chat "chạy lệnh 3" không dừng ở `lap_kq3.py`. Thứ tự trong cùng Lệnh 3: KQ3 chốt (`lap_kq3.py`), bóc tách TNDN và cấu thành, bản gửi công ty (`bo_dung/chay.py --thu` rồi không `--thu`), kiểm bằng `scripts/kiem_ban_gui.py`. Tệp giải trình 10 sheet chỉ dùng nội bộ. Không gọi `chay_ho_so.py` khi chỉ chạy Lệnh 3.

**Gộp bản giải trình và đồng bộ KQ3:**
- Chỉ một bản gửi công ty. Nếu có hai bản giải trình (danh mục câu hỏi và bản chi tiết), gộp nội dung trùng vào một câu, giữ số liệu của bản đã đối chiếu với nguồn; câu nào lệch số thì sửa theo nguồn.
- Bản gộp và KQ3 phải cùng số: đối chiếu từng câu với dòng KQ3 tương ứng trước khi giao.
- Bản gửi theo N10 và `references/boc-tach-tndn-va-ban-gui-nnt.md`: không đưa danh sách cảnh báo F0, F1, Công an; mức rủi ro; số ước tính, tỷ lệ giả định; mã quy tắc; ghi chú nội bộ; thông tin bên thứ ba lấy từ dữ liệu ngành thuế (tên người khác đứng căn cước, thu nhập ở nơi khác). Thông tin lao động của chính công ty chỉ ghi ở mức câu hỏi cần, không kèm sheet danh sách định danh cá nhân. Tệp giải trình nội bộ không gửi nguyên trạng.
- Mỗi câu có "Xem tại" trỏ đến sheet chứng minh nằm trong chính bản gửi.

**Công ty kinh doanh vận tải, cho thuê xe (chốt 11/12/2026):** bản gửi bắt buộc có bảng tính đơn giá theo từng xe. Khai `"kinh_doanh_van_tai": true` trong cấu hình hồ sơ để `chay_ho_so.py` tự thêm; làm tay: `python skills/giai-doan-3-hoan-chinh-ho-so/scripts/them_bang_don_gia_xe.py <bản gửi> --ra <tệp mới> --ghi-chu "<số xăng dầu, giá vốn của công ty>"`, rồi mở Excel tính lại và chạy `kiem_ban_gui.py`. Mẫu gốc: `giai-doan-3-hoan-chinh-ho-so/references/mau/bang_tinh_don_gia_xe_van_tai.xls`. Công ty tự điền; không điền định mức, giá nhiên liệu thay công ty.

## Giao kết quả và sửa bộ tính (chốt 11/12/2026)

- Tệp ở thư mục hồ sơ đang mở trong Excel hoặc mới hơn bản trong brain thì không ghi đè. So ô với bản máy lập; có công thức, ghi chú cán bộ thêm tay thì giữ tệp đó, chép bản mới theo số phiên bản mới và báo rõ phần chưa mang sang. Chỉ mang sang khi cán bộ đồng ý.
- Sửa cách tính: chạy kiểm thử, chạy lại hồ sơ, so số trước và sau, giải thích mọi chênh lệch kể cả chênh ngoài phần định sửa. Nêu bản cũ nào không được dùng.
- Hồ sơ khác đã chạy trước khi sửa lỗi thì chạy lại trước khi dùng kết quả cũ.
- Phân tích mới (ví dụ bảng lương): lập tệp nội bộ và báo cáo trước; cán bộ đồng ý mới đưa thành câu hỏi. Câu đã vào lệnh chung thì lần sau tự sinh, không hỏi lại.
