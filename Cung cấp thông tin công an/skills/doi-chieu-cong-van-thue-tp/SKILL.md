---
name: Đối chiếu công văn với Thuế thành phố
description: "Đối chiếu công văn Thuế TP với sổ TCS3, lọc chưa xong, xuất Excel đôn đốc KT1-KT3 và bảng báo Thuế thành phố."
group: Tài chính
updated: '2026-12-14'
---

# Đối chiếu công văn với Thuế thành phố

Skill này đối chiếu file theo dõi của Thuế thành phố Đồng Nai với sổ TCS3, rồi lập bảng đôn đốc nội bộ và việc cần báo lại Thuế TP. Không bóc CV MOI, không ghi sổ sống, không soạn công văn phúc đáp.

## Khi nào dùng

- Đọc / phân tích file trong thư mục `DOI CHIEU THUẾ TP` (`Thang 11.xlsx`, `TH THEO DOI CONG AN-thang 12.xlsx`, bản tháng khác).
- Bóc công văn giao TCS3 Đồng Nai ở trạng thái chưa hoàn thành.
- Đối chiếu với `Bao_cao_cong_van.xlsx` rồi báo kết quả cung cấp hồ sơ của TCS3.
- Lập Excel đôn đốc tách KT1 / KT2 / KT3 và bảng việc báo Thuế TP.

Không dùng skill này khi:

- Tiếp nhận `CV MOI`, phân tổ, ghi sổ: `theo-doi-cung-cap-ca`.
- Dự thảo công văn / tờ trình (kính gửi Thuế TP khi có `DON-KTr1`): `tra-loi-cong-van`.
- Đổi tên thư mục `-R`: `dong-bo-thu-muc-ca`.

## Chuẩn bị

- Thư mục Thuế TP: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\2. CUNG CAP THONG TIN THUE TINH\DOI CHIEU THUẾ TP`
- Sổ TCS3: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx` (sheet `NHAP_HO_SO`, `DASHBOARD`)
- Ngày đối chiếu: ngày thật lúc chạy (khối BÂY GIỜ), không đoán
- Đọc sổ bằng `openpyxl` `data_only=True`. Cấm `openpyxl.save` workbook sống. Ghi sổ chỉ khi anh ra lệnh, theo `theo-doi-cung-cap-ca` / `scripts/ghi-so-bao-cao-an-toan.py`
- Chi tiết khóa khớp và 6 nhóm lệch: `references/khop-so-va-phan-loai.md`

## Quy trình

1. **Chốt file nguồn.** Anh chỉ file nào thì dùng file đó. Không chỉ thì lấy file tháng mới nhất trong thư mục trên (ưu tiên `TH THEO DOI CONG AN-thang N.xlsx`, rồi `Thang N.xlsx`). Sheet dữ liệu: `CÔNG VĂN`. Tiêu đề cột ở **dòng 3**.

2. **Đọc file Thuế TP.** Cột: A STT, B SỐ CÔNG VĂN, C NGÀY CV, D NƠI GỬI, E NỘI DUNG, F SỐ ĐẾN(THUẾ), G NGÀY CV(THUẾ), H PHÒNG XỬ LÝ, I TRẠNG THÁI XỬ LÝ, J VB trả lời, K GHI CHÚ, L Theo dõi hồ sơ, **cột M (index 12) nhãn TCS/TNCN** dù tiêu đề trống. Trạng thái là chữ tự do, không enum.

3. **Gắn TCS3 trên file TP.** Quét H, I, J, K, L và cột M. Khớp không phân biệt hoa thường, bỏ dấu khi cần: `TCS3`, `TCS 3`, `thuế cơ sở 3`. Một dòng gắn TCS3 khi bất kỳ ô nào chứa nhãn đó. **Không** dừng ở cột H: lần Tháng 11, 34799 và 1625 không gắn TCS3 ở phòng xử lý nhưng sổ TCS3 còn 46 DN đang mở.

4. **Đọc sổ TCS3.** `NHAP_HO_SO` dữ liệu từ dòng 5. Điền xuôi (forward-fill) các cột nhóm: C SỐ CV, D NGÀY CV, E CƠ QUAN, F SỐ CV THUẾ TP, G NGÀY CV ĐẾN. Dòng con để trống A:I; khớp theo số CV đã điền xuôi. Tổ TCS3 = cột M là `KT1` / `KT2` / `KT3` (kể cả `1`/`2`/`3`). Cột O tình trạng, N cán bộ, J MST, K tên, Q ngày giao, R hạn, T tạm ngưng.

5. **Khớp số công văn.** Lấy khóa số: dãy 3-6 chữ số đầu của số hiệu (`19981/CV-CSHS-Đ3` = `19981`). Khớp khóa số, không khớp chuỗi nguyên văn (`19981/CV-CSHS(Đ3)` vẫn là `19981`). Số gần 1 chữ số (C46028 vs C46027) **không** gộp im lặng: ghi "số gần, cần anh chốt" rồi để riêng hai dòng.

6. **Phân 6 nhóm lệch.** Xem `references/khop-so-va-phan-loai.md`. "Chưa hoàn thành" có hai nghĩa, phải tách:
   - Phía Thuế TP: chưa có dòng trả lời TCS3, hoặc ghi còn thiếu TCS3.
   - Phía sổ TCS3: `Mới` / `Đang xử lý` / `Đang trình ký`.

7. **Đôn đốc nội bộ.** Mọi dòng KT1+KT2+KT3 đang mở trên sổ (không chỉ CV đã gắn TCS3 trên file TP). 1 dòng = 1 DN. Quá hạn khi cột R có ngày và ngày đó < hôm nay. Tách 3 sheet tổ.

8. **Việc báo Thuế TP.** Gom theo công văn, không theo từng DN:
   - Sổ đã xong, file TP còn ghi thiếu TCS3.
   - File TP chưa ghi số CV trả lời TCS3 dù sổ đã hoàn thành.
   - CV lớn phần TCS3 còn mở (kể cả TP không gắn TCS3).
   - Số hiệu lệch / chưa ghi sổ / cá nhân TNCN không có trên `NHAP_HO_SO`.
   Ưu tiên 1: còn mở trên cả hai, TP ghi thiếu trong khi sổ đã xong, số gần, CV lớn còn mở, CV TCS3 chưa vào sổ.

9. **KPI.** Đọc `DASHBOARD` (A9 công văn, G9 công ty TCS3, thẻ tồn/HT) **và** đếm sống dòng KT1+KT2+KT3 đang mở. Hai số khác nhau là đúng: DASHBOARD theo mốc KPI 01/12 (`theo-doi-cung-cap-ca/references/dashboard-kpi-tcs3.md`); đôn đốc dùng đếm sống. Không lấy số cache của lần chạy trước.

10. **Xuất file.** Excel 7 sheet, phông Arial 10-11, hàng tiêu đề nền `#1B365D` chữ trắng, freeze + AutoFilter, tô trạng thái: Mới vàng, Đang xử lý cam, Đang trình ký xanh dương, Đã hoàn thành xanh lá.
    - `TONG_HOP` - số DN mở theo tổ, số việc báo TP, số quá hạn, 5 việc ưu tiên 1
    - `DON_DOC_KT1` / `DON_DOC_KT2` / `DON_DOC_KT3` / `DON_DOC_TAT_CA` - cột: STT, Tổ KT, Số CV, Ngày CV, Ngày đến, MST, Tên DN, Cán bộ xử lý, Tình trạng, Hạn thực hiện, Quá hạn?, Tạm ngưng, Ngày giao, Nhóm việc, Việc cần làm, Ghi chú nguồn
    - `BAO_THUE_TP` - cột: STT, Ưu tiên, Nhóm việc, Số CV, Ngày CV, Tổ / bộ phận, MST, Tên DN / phạm vi, Trạng thái sổ TCS3, Trạng thái file Thuế TP, Nội dung báo Thuế TP, Ghi chú
    - `HUONG_DAN` - cách đọc từng sheet, ngày lập, đường dẫn nguồn
    Tên: `don-doc-bao-thue-tp-tcs3-YYYY-MM-DD.xlsx`. Lưu `exports/` trong vault **và** một bản cạnh file nguồn trên Drive. Báo cáo Markdown: `ho-so-cv-moi-YYYY-MM/doi-chieu-thang-N-tcs3-YYYY-MM-DD.md`.

11. **Việc ngoài skill.** Soạn phiếu / công văn gửi Thuế TP, ghi sổ CV còn thiếu (như 2552), sửa số trên file TP: chỉ làm khi anh ra lệnh. Đề xuất trong chat, không tự làm.

## Bẫy

- Lọc TCS3 chỉ ở cột PHÒNG XỬ LÝ: sót CV lớn.
- Khớp số CV nguyên văn, không điền xuôi dòng con: ra hàng "rỗng" giả.
- Gộp số gần thành một vụ mà không hỏi.
- Lấy tồn DASHBOARD thay cho danh sách đôn đốc.
- Ghi `openpyxl.save` vào `Bao_cao_cong_van.xlsx`.
- Đưa cá nhân TNCN trên file TP vào đôn đốc tổ KT (không có dòng `NHAP_HO_SO`).
- Dùng số liệu lần chạy cũ cho kỳ hiện tại.

## Kiểm chứng

- Số dòng `DON_DOC_KT1` + `KT2` + `KT3` = `DON_DOC_TAT_CA` = số DN KT1+KT2+KT3 đang mở vừa đếm.
- Mở lại 3 CV mẫu trên cả hai file: khóa số khớp, tình trạng không bịa.
- 34799 / 1625 (hoặc CV lớn tương tự kỳ này) có mặt trên đôn đốc dù TP không gắn TCS3.
- Cả hai bản Excel mở được, đủ 7 sheet, không ô `#REF!`.

## Lịch sử (tự học)

- [2026-12-14] Đóng quy trình từ lần đối chiếu `Thang 11.xlsx` ngày 07/12: 65 CV trên file TP, 24 gắn TCS3, sổ sống 76 DN / 29 CV đang mở; bẫy COL_M, khóa số, CV lớn không gắn TCS3, KPI DASHBOARD khác đếm sống.
---
