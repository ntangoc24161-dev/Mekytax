---
name: Tổng hợp TNCN và tra cứu đa nguồn
description: "Tổng hợp QTT TNCN, tờ khai quý, danh sách NLĐ và tra cứu đa nguồn; đối chiếu TC22/TC23."
group: Tài chính
updated: '2026-12-08'
---
> **Hợp đồng đầu ra v1.4:** module nội bộ. Kết quả ghi vào sheet đích của sáu tệp KQ (xem skills/phan-tich-ho-so-thue/playbook-lenh-theo-buoc.md). Không giao tệp chuyên đề Tong_hop_*/Doi_chieu_* / Master 8 sheet như sản phẩm.

# Tổng hợp TNCN và tra cứu đa nguồn

Bóc XML quyết toán TNCN (mẫu 953 / 05/QTT), tờ khai khấu trừ quý (05/KK), phụ lục NLĐ; đối chiếu quý vs năm (TC22) và chi phí lương BCTC (TC23); nếu có file tra cứu đa nguồn thì rà 1 nguồn / nhiều nguồn và trùng CCCD.

Skill trục: `phan-tich-ho-so-thue` playbook Bước 4. Chính sách Luật 109/2025 nằm ở skill `thue-tncn` (shared-skills), **không** thay skill này. Loại lương chủ DNTN / chủ TNHH MTV kiêm GĐ: skill `loai-luong-chu-dntn-tnhh-mtv` (Bước 4b), không gộp vào skill này. Playbook lệnh: `playbook-lenh.md`.

Đầu vào NLĐ thô: `tong-hop-dau-vao-hddt-bang-ke-nld`.

## Khi nào dùng

- "tổng hợp TNCN", "QTT TNCN", "đa nguồn", "trùng CCCD", "TC22 TC23", "05/KK vs quyết toán năm".
- Đã có XML TNCN trong `1.1. To khai XML/`.

## Chuẩn bị

1. XML QTT TNCN các năm trong kỳ; tốt hơn đủ 05/KK quý.
2. Phụ lục 05-1/BK-TNCN hoặc 05-2.
3. (Tuỳ chọn) file tra cứu TNCN đa nguồn tại `3.3. Tra cuu TNCN da nguon & Nhan su/`.
4. (Tuỳ chọn) bảng lương / TK 334, 622, 641, 642 để TC23.
5. Bảng kê NLĐ đã gộp (mẫu 02) nếu có.

## Quy trình

1. Đọc XML QTT từng năm: số NLĐ, tổng TNCT, số thuế phải nộp / đã khấu trừ / nộp thừa thiếu.
2. Ghép tờ khai quý 05/KK vs quyết toán năm (TC22). Liệt kê quý thiếu XML, không bịa số.
3. Xuất / cập nhật danh sách NLĐ theo năm vào `1.4. Tong hop danh sach NLD theo QTT TNCN/` và `cau-thanh/`.
4. Nguồn 05-2, công ty không trích 10%: đánh dấu đề xuất kiểm tra cam kết.
5. Nếu có file đa nguồn ở `3.3`: map CCCD/MST cá nhân; kết luận 1 nguồn hay ≥ 2 nguồn; thuế khấu trừ nơi khác; **trùng CCCD** (1 số gắn nhiều họ tên).
6. TC23: dòng tiền / chi phí lương BCTC vs TNCT trên QTT. Nhớ 622 trên giá thành thường chỉ công nhân trực tiếp; QTT gồm cả 641/642.
7. Ghi sheet `KQ2_TNCN_LD2` của KQ2.1: bảng số + khối nhận xét module (kê khai/khấu trừ/đa nguồn/trùng CCCD, ngoại lệ 3.4). Thiếu đa nguồn: vẫn lập QTT, ghi `thiếu nguồn 3.3`. Mức rủi ro/điểm/đề cương vẫn chỉ ở KQ3.

File: `Tong_hop_TNCN_va_Da_nguon_<MST>_<KY>.xlsx` tại `cau-thanh/`.

## Phần III, IV và định danh NLĐ (`KQ2_TNCN_LD2`)

Phần III: mỗi người một dòng (số năm, các năm, TNCT tích lũy, bảo hiểm, thuế đã khấu trừ). Phần IV: tổng 4 quý so với QTT năm; không có tờ khai quý thì để trống, không điền 0.

Sheet nguồn `2. Danh sach NLĐ (05-1BK)`: tiêu đề dòng 4, dữ liệu từ dòng 5; đọc theo tên cột (bản đã gặp: MST cá nhân cột D, Tổng TNCT cột H, Giảm trừ BHBB cột L, Thuế đã khấu trừ cột P).

**Kiểm bắt buộc trước khi ghi KQ2.1 (Phần I và III):**
- Tổng TNCT từng năm của danh sách NLĐ phải bằng TNCT theo QTT ở Phần I, và số dòng từng năm bằng số lao động. Lệch thì dừng, tìm dòng thiếu MST hoặc dòng trùng trước khi ghi.
- Đếm người theo định danh đã ghép, không theo số dòng hay số MST khác nhau.

**Quy tắc định danh NLĐ (mọi phép gộp đều ghi cờ để cán bộ xác nhận):**
- Số 12 chữ số ở cột MST là số định danh cá nhân, được dùng làm MST từ 01/7/2025 (Thông tư 86/2024/TT-BTC); tờ khai bổ sung nộp sau mốc này cho năm cũ cũng có thể ghi như vậy. **Giữ nguyên ở cột MST**, đồng thời ghi vào cột CCCD. Không xóa MST, không coi là lỗi.
- Cùng một người có thể mang MST 10 số ở năm cũ và số định danh 12 số ở năm mới. Phải ghép hai mã thành một dòng, nếu không sẽ đếm trùng người: ghép theo CCCD (Phần II hoặc tra cứu đa nguồn); không có CCCD thì ghép theo họ tên khi chỉ có đúng một MST 10 số trùng tên.
- Dòng trống MST, cùng họ tên với một MST duy nhất ở năm khác: gộp theo tên.
- Trùng tên mà có từ hai mã trở lên, hoặc không ghép được: để riêng, ghi "cần xác định".
- Nguồn thường không có CCCD. Cột "đa nguồn" và "trùng CCCD" chỉ kiểm được khi có CCCD; dòng thiếu ghi rõ "chưa kiểm được", không ghi "Không".

**Sửa sheet có công thức:** khối Phần III của mẫu chỉ có 25 dòng, số người thật thường nhiều hơn. Không dùng chèn dòng tự động của thư viện (openpyxl không cập nhật tham chiếu). Khi mở rộng, dịch toàn bộ tham chiếu tới các dòng nằm sau khối (cùng sheet và sheet khác trỏ vào, ví dụ `KQ2_Tong_hop_co`), cập nhật merge, chiều cao dòng, định dạng có điều kiện. Sao lưu tệp gốc trước; mỗi lần chạy lại dựng từ bản sao lưu.

## Định dạng số tiền

Hiển thị chuẩn VN: `.` hàng nghìn, `,` phần lẻ. Excel `#,##0` / `#,##0.00`. Cấm ô text bắt đầu bằng `=`.

## Bẫy

- Coi 622 giá thành = toàn bộ quỹ lương QTT.
- Kết luận 100% 1 nguồn khi chưa có file `3.3`.
- Bỏ qua trùng CCCD khác họ tên.
- Điền 0 giả cho quý thiếu XML.
- Coi số định danh 12 số là CCCD ghi nhầm rồi xóa MST.
- Đếm một người thành hai vì đổi từ MST 10 số sang số định danh.
- Bỏ dòng thiếu MST khi gộp, làm tổng thấp hơn QTT.

## Kiểm chứng

- Đủ năm có XML QTT; quý thiếu được liệt kê.
- Tổng TNCT và số dòng từng năm ở Phần III khớp Phần I; mọi phép gộp có cờ.
- Sheet Master có nhận xét, không chỉ bảng số.
- Trùng CCCD (nếu có file đa nguồn) được nêu tên/năm.
- Bước tiếp: Master 28 TC trong `phan-tich-ho-so-thue`.
