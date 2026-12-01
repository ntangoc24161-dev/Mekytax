---
name: Quản lý rủi ro tuân thủ thuế
description: "QLRR tuân thủ thuế: Luật 108/2025, TT 94/2026, mức tuân thủ và rủi ro, bộ chỉ số, 5 bước xử lý rủi ro."
group: Tài chính
---

# Quản lý rủi ro tuân thủ thuế (QLRRTT)

Khung chọn đối tượng và phân bổ biện pháp quản lý thuế theo mức tuân thủ / rủi ro. Căn cứ hiện hành: Luật QLT 108/2025 và TT 94/2026/TT-BTC. Khung 5 bước lấy từ slide QLRR 29-30/12/2025 (lập theo TT 31/2021, đã bị thay).

## Căn cứ từ 01/07/2026 (đã đối chiếu văn bản gốc ngày 30/11/2026)

### Thông tư 94/2026/TT-BTC ngày 01/07/2026 (bản ký trên Cổng thông tin Chính phủ)
- Hiệu lực 01/07/2026, thay Thông tư 31/2021/TT-BTC ngày 17/05/2021 (Điều 23). Không có điều khoản chuyển tiếp riêng.
- Mức tuân thủ (Điều 10): 1 tuân thủ tốt; 2 trung bình; 3 thấp; 4 không tuân thủ. Tiêu chí ở Phụ lục I.
- Giám sát trọng điểm (Điều 9): có giao dịch ngân hàng đáng ngờ liên quan trốn thuế; bị khởi tố về thuế, hóa đơn, chứng từ; rủi ro cao thuộc chuyên đề trọng điểm; không tuân thủ, hoặc không giải trình hay giải trình không đủ theo yêu cầu.
- Rủi ro người nộp thuế (Điều 13): cao, trung bình, thấp.
- Kiểm tra tại trụ sở cơ quan thuế (Điều 15): rủi ro cao thì phân tích, lập danh sách trình kế hoạch kiểm tra; trung bình và thấp chưa kiểm tra.
- Hoàn thuế (Điều 16): GTGT rủi ro cao kiểm tra trước (có ngoại lệ điểm a.2); trung bình, thấp hoàn trước kiểm tra sau, phần có dấu hiệu rủi ro tạm dừng. Kiểm tra sau hoàn trong 1, 3, 5 năm theo mức cao, trung bình, thấp.
- Kiểm tra tại trụ sở người nộp thuế (Điều 17): chọn theo rủi ro không dưới 90%, ngẫu nhiên không quá 10%; ưu tiên rủi ro từ cao xuống; không chồng chéo.
- Miễn, giảm (Điều 19): rủi ro cao kiểm tra tại trụ sở người nộp thuế.
- Hóa đơn (Điều 20): rủi ro cao thì không chấp nhận đăng ký, ngừng sử dụng HĐĐT hoặc biện pháp quản lý khác; trung bình, thấp chọn mẫu rà soát.

### Quy trình kiểm tra thuế kèm QĐ 1161/QĐ-CT ngày 14/08/2026
- Kiểm tra tại trụ sở cơ quan thuế (Điều 8): rà soát, thông báo giải trình tối đa 2 lần, mỗi lần người nộp thuế có không quá 10 ngày làm việc; đủ cơ sở thì quyết định kiểm tra tại cơ quan thuế, không quá 10 ngày làm việc; không đủ thì ấn định hoặc chuyển kiểm tra tại trụ sở người nộp thuế.
- Lập kế hoạch (Điều 9, 10): theo Điều 17 TT 94; xét thêm người nộp thuế quá 5 năm chưa được kiểm tra.
- Kiểm tra tại trụ sở người nộp thuế (Điều 16, 17): mọi trường hợp phải có quyết định (mẫu 06/KTT, TT 89/2026); công bố trong 10 ngày làm việc; thời hạn không quá 20 ngày kể từ ngày công bố, gia hạn một lần không quá 20 ngày (giao dịch liên kết dài hơn).
- Chi tiết đầy đủ: skill `quy-trinh-kiem-tra-thue`.
- Tệp quy trình đã đọc không nêu văn bản bị thay thế; thông tin thay QĐ 970/QĐ-TCT lấy từ nguồn tư vấn.

## Khi nào dùng

- "quản lý rủi ro thuế", "QLRR", "chọn doanh nghiệp kiểm tra", "phân loại tuân thủ", "bộ chỉ số rủi ro hóa đơn/hoàn thuế".
- Lập hoặc giải thích kế hoạch thanh tra - kiểm tra, hoàn thuế, giám sát hóa đơn, hộ KD.
- Không dùng để mổ chi tiết một bộ BCTC/tờ khai cụ thể → `mo-ho-so-ttkt` hoặc `phan-tich-ho-so-thue`.
- Không dùng để tính mức phạt VPHC → `xu-phat-vphc-thue-hoa-don`.

## Chuẩn bị

- Xác định nghiệp vụ đang làm: kế hoạch TTKT / hoàn GTGT / hóa đơn / kiểm tra tại CQT / hộ KD.
- Lấy đúng bộ chỉ số - quy trình TCT của nghiệp vụ đó (xem bảng trong `references/bo-chi-so-tct.md`).
- Có thông tin ngoài hệ thống (tố cáo, CQĐT, ngân hàng…) thì thủ trưởng có thể đổi mức rủi ro theo thẩm quyền và chịu trách nhiệm.

## Cách chạy

1. Thu thập - làm sạch dữ liệu trong/ngoài ngành.
2. Đánh giá tuân thủ (4 mức) rồi phân loại rủi ro (cao, trung bình, thấp).
3. Chọn biện pháp tương ứng: hỗ trợ → giám sát → kiểm tra.
4. Ghi nhận kết quả xử lý để cập nhật tiêu chí chu kỳ sau.

## Quy trình (5 bước)

1. **Bối cảnh & dữ liệu**: mục tiêu CQT; khoảng trống dòng tiền - DT kê khai; TMĐT; TK cá nhân dùng cho KD.
2. **Tiêu chí & nhận diện**: bộ chỉ số theo nghiệp vụ; dấu hiệu bất thường HĐĐT vs tờ khai.
3. **Phân tích & xếp hạng**: ưu tiên chạy tự động trên ứng dụng; thủ công khi sự cố / dữ liệu chưa kịp cập nhật.
4. **Kế hoạch xử lý**: khớp biện pháp với mức tuân thủ + rủi ro + dấu hiệu thời điểm quyết định.
5. **Xử lý - theo dõi - đánh giá lại**: cập nhật kết quả; điều chỉnh chỉ số; kế hoạch nâng cao tuân thủ.

## Nguyên tắc

- Khuyến khích tuân thủ tự nguyện; can thiệp sớm; giảm tiếp xúc trực tiếp không cần thiết.
- Đánh giá phân loại thực hiện tự động; công chức làm đúng quy định được miễn trừ trách nhiệm cá nhân.
- Kết quả dùng để chọn biện pháp nghiệp vụ và xây kế hoạch nâng cao tuân thủ, không phải công bố xếp hạng cho NNT theo mặc định.

## Bẫy

- Chọn DN kiểm tra cảm tính, bỏ qua kết quả QLRR khi không có thông tin mới.
- Nhầm Luật 38 Điều 9 với Luật 108 Điều 32-34 khi trích dẫn sau 01/07/2026.
- Áp bộ chỉ số hoàn thuế cho việc chọn kế hoạch TTKT (sai nghiệp vụ).
- Quên cập nhật kết quả xử lý → vòng QLRR sau bị lệch.

## Kiểm chứng

- Nêu đúng nghiệp vụ + số quyết định bộ chỉ số/quy trình đang dùng.
- Có mức tuân thủ/rủi ro (hoặc nói rõ hệ thống chưa trả mức).
- Biện pháp đề xuất khớp mức rủi ro; có bước cập nhật ngược.

## Định dạng số tiền (bắt buộc)
- **Hiển thị** (chat, Markdown, báo cáo, ô text): dấu `.` phân cách hàng nghìn, dấu `,` phần lẻ.
- **Excel số thật:** `#,##0` hoặc `#,##0.00`.
- **Tỷ lệ %:** `12,34%`.
