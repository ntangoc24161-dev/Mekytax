---
name: Khấu hao tài sản cố định
description: "Kiểm TSCĐ, công cụ dụng cụ và chi phí khấu hao được trừ theo TT 45/2013, TT 96/2015, Luật 67/2025; bổ sung cho quy tắc TN20."
group: Tài chính
updated: '2026-11-30'
---
# Khấu hao tài sản cố định

## Khi nào dùng
- "khấu hao có đúng không", "tài sản này có phải TSCĐ", "xe trên 1,6 tỷ", "mua máy cũ trích mấy năm".
- Giai đoạn 2: bổ sung cho TN20 khi chỉ có BCTC và tờ khai (xem mục Quy trình, bước 1).
- Giai đoạn 3: khi có sổ TSCĐ, sổ công cụ dụng cụ, sổ cái.

Không tự kết luận truy thu. Mỗi dấu hiệu là điểm cần xem, kèm hồ sơ cần hỏi.

## Chuẩn bị
Sổ TSCĐ (dạng bảng danh sách), bảng tính khấu hao, sổ công cụ dụng cụ, sổ cái TK 211, 213, 214, 242, thông báo phương pháp khấu hao, hóa đơn, biên bản giao nhận, đăng ký xe.

## Cách chạy script
```
python scripts/kiem_khau_hao.py --nam 2025 --tscd <sổ TSCĐ> --ccdc <sổ CCDC> --tk214 <phát sinh Có TK 214> --khung MÃ_TS=D1
python -m unittest test_kiem_khau_hao          # chạy trong thư mục scripts
```
Mã khung xem `references/khung-khau-hao.csv`. Cán bộ hoặc người phân tích tự chọn nhóm cho từng tài sản. Script không đọc mẫu S21-DN.

| Mã | Điểm cần xem |
|---|---|
| KH01 | Khấu hao ghi lệch mức đường thẳng tính lại |
| KH02 | Nguyên giá dưới 30 triệu nhưng ghi TSCĐ |
| KH03 | Đơn giá từ 30 triệu nhưng ghi công cụ dụng cụ |
| KH04 | Công cụ dụng cụ phân bổ quá 36 tháng |
| KH05 | Ô tô đến 9 chỗ có nguyên giá vượt trần |
| KH06 | Thời gian trích ngoài khung |
| KH07 | Sổ TSCĐ không khớp TK 214 |

## Quy trình
1. **Khi chỉ có dữ liệu cơ quan thuế (TN20):** lấy từ BCTC nguyên giá, hao mòn lũy kế, khấu hao trong năm (thuyết minh, lưu chuyển tiền tệ gián tiếp nếu có). Xem khấu hao so nguyên giá bình quân và biến động so năm trước. Thiếu chỉ tiêu thì ghi "chưa đủ dữ liệu", không suy ra.
2. **Khi có sổ:** đối chiếu sổ TSCĐ với TK 211, 213, 214; chạy script cho từng năm.
3. Xem từng tài sản: tiêu chuẩn, nguyên giá, thời gian, phương pháp, mục đích sử dụng, hồ sơ sở hữu.
4. Xác định phần chi phí không được trừ (mục Thuế TNDN) và đối chiếu chỉ tiêu B4 trên tờ khai quyết toán để xem công ty đã tự loại chưa.
5. Ghi kết quả: tài sản, số tiền, căn cứ, hồ sơ cần hỏi, giải thích hợp pháp có thể có.

## Căn cứ kế toán, quản lý (TT 45/2013/TT-BTC)
**Tiêu chuẩn TSCĐ (Điều 3), đủ cả ba:** chắc chắn thu lợi ích kinh tế; thời gian sử dụng trên 1 năm; nguyên giá xác định tin cậy, từ 30.000.000 đồng.

**Nguyên giá (Điều 4):**
- Mua sắm (mới hoặc cũ): giá thực tế phải trả + thuế không được hoàn + chi phí trực tiếp đến khi sẵn sàng sử dụng, **gồm cả lãi vay trong quá trình đầu tư mua sắm**, vận chuyển, nâng cấp, lắp đặt, chạy thử, lệ phí trước bạ.
- Trả chậm, trả góp: theo giá trả tiền ngay, không gồm lãi trả chậm.
- Trao đổi tài sản tương tự: giá trị còn lại của tài sản đem đổi.
- Nhà gắn với quyền sử dụng đất: tách giá trị quyền sử dụng đất.
- Chỉ được đổi nguyên giá khi đánh giá lại theo trường hợp quy định, nâng cấp, hoặc tháo dỡ bộ phận; phải lập biên bản.

**Nâng cấp, sửa chữa (Điều 7):** nâng cấp tăng nguyên giá; sửa chữa vào chi phí hoặc phân bổ tối đa 3 năm.

**Trích khấu hao (Điều 9):**
- Mọi TSCĐ hiện có đều trích, trừ: đã khấu hao hết; chưa khấu hao hết bị mất; không thuộc sở hữu (trừ thuê tài chính); không theo dõi trong sổ; dùng cho phúc lợi; từ viện trợ cho nghiên cứu khoa học; quyền sử dụng đất lâu dài.
- **Ngoại lệ vẫn được trích:** nhà nghỉ giữa ca, nhà ăn giữa ca, nhà thay quần áo, nhà vệ sinh, bể nước sạch, nhà để xe, phòng y tế, xe đưa đón người lao động, cơ sở đào tạo, nhà ở cho người lao động do doanh nghiệp đầu tư.
- Trích hoặc thôi trích theo **số ngày** trong tháng tài sản tăng, giảm.

**Thời gian trích (Điều 10, 11):**
- Tài sản mới: trong khung Phụ lục 1 (`references/khung-khau-hao.csv`).
- **Tài sản đã qua sử dụng:** giá trị hợp lý × thời gian trích của tài sản mới cùng loại ÷ giá bán tài sản mới cùng loại.
- Ngoài khung: phải có phương án được duyệt (Bộ Tài chính hoặc Sở Tài chính tùy loại doanh nghiệp), thông báo cơ quan thuế trong 20 ngày. Mỗi tài sản đổi một lần; không vượt tuổi thọ kỹ thuật; không làm đổi lãi thành lỗ hoặc ngược lại.
- Vô hình: tối đa 20 năm; quyền sử dụng đất có thời hạn theo thời hạn được dùng.

**Phương pháp (Điều 13, Phụ lục 2):** phải thông báo cơ quan thuế trước khi trích, dùng nhất quán, mỗi tài sản đổi phương pháp một lần.
- Đường thẳng. Khấu hao nhanh tối đa 2 lần, chỉ khi hoạt động hiệu quả cao và **phải có lãi**; áp dụng máy móc thiết bị, dụng cụ đo lường, phương tiện vận tải, dụng cụ quản lý, súc vật, vườn cây.
- Số dư giảm dần có điều chỉnh: lĩnh vực công nghệ thay đổi nhanh, tài sản mới, máy móc thiết bị và dụng cụ đo lường. Hệ số: **đến 4 năm 1,5; trên 4 năm 2,0** (bản docx và một nguồn thứ cấp; chưa đối chiếu công báo). Khi mức năm bằng hoặc thấp hơn giá trị còn lại chia số năm còn lại thì chuyển sang chia đều.
- Theo sản lượng: trực tiếp sản xuất, xác định được công suất thiết kế, công suất thực tế bình quân tháng không dưới 100% (bản gốc; xem mục Chưa xác minh).

**Thuê tài chính:** bên thuê trích như tài sản của mình; cam kết không mua lại thì được trích theo thời hạn thuê.

**Văn bản sửa đổi** (đọc qua nguồn thứ cấp): TT 147/2016 (thêm loại tài sản kết cấu hạ tầng Nhà nước đầu tư; dự án BOT, BCC); TT 28/2017 (nhà hỗn hợp); TT 30/2025 (từ 15/07/2025, giãn khấu hao tại một số doanh nghiệp 100% vốn Nhà nước). TT 141/2025 theo tên gọi áp cho tài sản cơ quan, đơn vị và tài sản Nhà nước giao, không dùng cho TSCĐ của doanh nghiệp.

## Thuế TNDN: chi phí khấu hao không được trừ
**Kỳ đến hết 2024: TT 96/2015 Điều 4, mục 2.2. Kỳ từ 2025: NĐ 320/2025 Điều 10 khoản 6** (hiệu lực 15/12/2025, áp dụng từ kỳ 2025). Nội dung các điểm dưới đây giống nhau ở hai văn bản, kể cả mức 1,6 tỷ:
- Tài sản không dùng cho sản xuất kinh doanh (trừ nhóm phục vụ người lao động nêu trong văn bản, được trừ).
- Không có giấy tờ chứng minh sở hữu (trừ thuê mua tài chính).
- Không quản lý, theo dõi, hạch toán trong sổ.
- Phần vượt mức của chế độ khấu hao Bộ Tài chính.
- Tài sản đã khấu hao hết.
- Phần khấu hao ứng nguyên giá **vượt 1,6 tỷ đồng/xe** ô tô chở người đến 9 chỗ (trừ xe kinh doanh vận tải khách, du lịch, khách sạn, xe mẫu và lái thử); tàu bay, du thuyền không dùng kinh doanh vận chuyển, du lịch.
- Công trình trên đất phần không dùng cho kinh doanh; công trình thiếu hồ sơ đất, hóa đơn, theo dõi.
- Quyền sử dụng đất lâu dài.
- Tạm dừng dưới 9 tháng do mùa vụ, dưới 12 tháng để sửa chữa, di dời, bảo dưỡng: vẫn được trừ nếu có hồ sơ.
- Công cụ dụng cụ phân bổ tối đa 3 năm. Phải thông báo phương pháp khấu hao trước khi trích.

**Riêng từ 2025:** Luật 67/2025 Điều 9 khoản 2 điểm e, l; thuế GTGT đầu vào ứng phần giá trị xe đến 9 chỗ vượt mức không được trừ. Tài sản đã khấu hao hết: NĐ 320 có ngoại lệ khi cơ quan có thẩm quyền cho phép đánh giá lại. Có dự thảo sửa NĐ 320 trong năm 2026: kiểm tra đã ban hành chưa.

## Bẫy
- Cho rằng tài sản phục vụ người lao động (nhà ăn, nhà để xe, xe đưa đón) không được trích: sai.
- Áp công thức tuổi thọ còn lại cho tài sản cũ: sai công thức.
- Coi khoản từ 30 triệu ghi công cụ dụng cụ là truy thu: phải xem có đúng một tài sản đơn lẻ không, và chênh lệch giữa phân bổ với khấu hao trong kỳ.
- Coi xe bán tải là "ô tô chở người": xem đăng ký xe.
- Khấu hao lệch mức đường thẳng chưa chắc sai (nâng cấp, tạm dừng, khấu hao nhanh).
- Bù trừ: phần đã tự loại ở chỉ tiêu B4 không tính lại lần hai.

## Chưa xác minh
- TT 20/2026 (hướng dẫn NĐ 320) chưa đọc.
- Bản hợp nhất TT 45 sau sửa đổi (gồm điều kiện công suất của phương pháp sản lượng).
- Mức phạt, tiền chậm nộp: dùng `xu-phat-vphc-thue-hoa-don`.

## Kiểm chứng
Tính tay lại ít nhất một tài sản; tổng hao mòn khớp TK 214; mỗi dấu hiệu ghi rõ kỳ áp dụng của căn cứ.
