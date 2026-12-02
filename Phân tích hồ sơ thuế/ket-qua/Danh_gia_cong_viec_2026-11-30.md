# Tổng hợp và đánh giá công việc ngày 30/11/2026

Hồ sơ chính: THÀNH SEN, MST 3603403068, kỳ 2024-2025. Tài liệu nội bộ, không gửi ra ngoài.

Cách lập: dựa trên tệp kết quả, bộ nhớ và nhật ký trong brain, nội dung skill, trợ lý, quy trình, và kết quả tìm kiếm trên mạng. Phần so sánh bên ngoài dựa trên tóm tắt kết quả tìm kiếm, tôi **chưa cài thử** công cụ nào.

## Cập nhật sau khi làm đợt 1 (cùng ngày)

- Đã chốt: BCTC 2025 dùng bản công ty; nhà cung cấp mua vào chỉ so sheet F0; bộ trong brain là bộ chính thức. Skill **chưa** sửa theo các quyết định này.
- Đã lập KQ3 v7: 53 quy tắc đã chạy; Cao 14, Trung bình 15, Thấp 1. GT07 còn 3.027.363; GT08 còn 544.677.760; KH02 mới chạy 2.944.444.944; TT05 cập nhật 8.773.169.584.
- Phát hiện thêm: hóa đơn Đại Hoàng Dương ghi nhầm số từng bị cộng hai lần (491.879.677) vào KQ2.1 và Top-5; đã sửa.
- Kiểm lại từ tệp gốc 10 phát hiện: 8 khớp; TN18 khớp phần mua hàng nhưng có 3 phiếu cần cán bộ xem; DT02 chưa kiểm độc lập được.
- Script đã lưu tại `ket-qua/THANH_SEN_3603403068/_script/`.

Các mục bên dưới mô tả tình trạng **trước** đợt 1.

## 0. Kết luận chính

1. Khối lượng làm được lớn: đủ KQ1, KQ2.1, KQ2.2, KQ3 và thêm các bảng đào sâu công nợ, TNCN, nhập kho.
2. Chất lượng **chưa đủ để dùng ngay**: KQ3 v6 còn sai GT07, và nhiều phát hiện mới chưa vào KQ3.
3. Đang tồn tại **hai bộ kết quả** cho cùng một doanh nghiệp, số liệu khác nhau.
4. Có **mâu thuẫn giữa skill và quyết định hôm nay** (nguồn BCTC, cách so nhà cung cấp). Cần chốt trước khi áp cho hồ sơ khác.
5. Điểm yếu gốc: phần tính toán nằm trong **script tạm**, không nằm trong skill. Làm lại cho doanh nghiệp khác gần như phải viết lại, và lỗi cũ dễ lặp.

## 1. Việc đã làm trong ngày

### 1.1. Luồng buổi sáng và trưa (theo nhật ký brain)

| Việc | Sản phẩm |
|---|---|
| Báo cáo tiến độ, chạy tiếp GĐ2, GĐ3 | KQ2, KQ3 v1 trong thư mục `4. KET QUA PHAN TICH` |
| Chỉnh theo mẫu KQ2.1, dựng IN05, KQ2_TNCN_LD2 | KQ2 v3, v4; sửa KQ1.1 v1 |
| Lập Nhật ký chung từ sổ kế toán | `NHAT_KY_CHUNG_3603403068_2024-2025.xlsx`; skill mới `nhat-ky-chung-chuan-hoa` |
| Ghi tiến độ hồ sơ Phúc Nguyên Tiến | Chỉ ghi nhớ, không thuộc đánh giá này |

Nhật ký chung: 2.684 dòng (2024), 3.314 dòng (2025); phát sinh khớp bảng cân đối tài khoản; còn 152 chứng từ chưa tự cân.

### 1.2. Luồng chiều và tối (phiên này), tại `ket-qua/THANH_SEN_3603403068/`

| Nhóm việc | Kết quả | Trạng thái |
|---|---|---|
| Bóc các sheet IN còn thiếu | IN08 đến IN11, IN13; sửa IN02, IN09 | Xong |
| KQ1.1, KQ1.2, KQ1.3 | Cập nhật theo dữ liệu mới | Xong, mức hồ sơ B chưa đánh giá lại |
| KQ2.1 | GTGT theo quý, NCC 100%, so sổ F0, trạng thái đăng ký thuế, TNCN đa nguồn | Xong |
| KQ2.2 | 511/632, kho, TK 154, công nợ theo đối tượng, nhập kho so hóa đơn | Xong, chưa viết đủ khối nhận xét module |
| KQ3 | v2 đến v6; v6: 52 quy tắc đã chạy, 11 thiếu dữ liệu, 13 chưa lập phép tính, 4 treo; Cao 13, Trung bình 15, Thấp 1 | **Cần v7** |
| Giải trình | 10 sheet, thêm ngày bắt đầu hoạt động, ngày hóa đơn | Chưa có nội dung công nợ, nhập kho mới |

### 1.3. Phát hiện đáng chú ý (đều cần xác minh)

- Công nợ: 2025 chi quỹ trả lại tiền ứng cho khách 1.980.179.121; người bán trả lại 1.206.190.156; Tân Tài Lộc ứng 4.320.258.380, hai năm không có hóa đơn.
- Kho: 2024 có 8 phiếu nhập ghi ngày 01/04 (1.666.532.918) trước ngày hóa đơn; 2025 mua vật tư không qua kho 2.944.444.944.
- TNCN: 21 người không hợp đồng năm 2024 không khấu trừ 10% (1.775.827.763); 2 CCCD không khớp họ tên.
- Tiền mặt: 20 khoản chi mua hàng đạt ngưỡng (845.690.478).
- BCTC 2025 có hai bản lệch lớn (phải trả người bán 2,94 tỷ so 10,17 tỷ).

## 2. Đánh giá chất lượng

### 2.1. Làm được
- Số liệu truy được về tệp nguồn; nhiều chỉ tiêu khớp chéo (doanh thu 8 quý, sổ cái, tồn kho, công nợ).
- Giữ lịch sử phiên bản KQ3; không ghi đè tệp nguồn.
- Phần chưa có dữ liệu được ghi là thiếu, không điền 0.

### 2.2. Lỗi đã phát sinh trong ngày (đã sửa trừ chỗ ghi rõ)

| Lỗi | Hậu quả | Nguyên nhân gốc |
|---|---|---|
| Chỉ tính hóa đơn trạng thái "mới" | GT01, TN02, DQ07 sai | Làm khác quy tắc đã có trong skill GĐ2 |
| IN02 doanh số bán bằng 0, thiếu mua 2025 | Sai đối chiếu | Không kiểm khớp dòng tổng sau khi nạp |
| IN09 cộng trùng dòng tổng | Từng báo "khớp" sai | Không kiểm chéo với TK 152 |
| 7 hóa đơn bán hàng bị tính 0 | Lệch giả, thiếu giá trị mua | Chưa có quy tắc cho hóa đơn không có giá chưa thuế |
| Báo "thiếu nguồn" IN07, 05-1 trong khi đã có | Kết luận sai khả năng chạy | Không đọc kỹ thư mục và XML |
| Ghép đối tượng công nợ sót mã nội bộ | 1 cờ sai | Ghép theo tên, thiếu bảng bí danh |
| **GT07 trong v6 (chưa sửa)** | Mức Cao 494,9 triệu, chủ yếu là sai | Công ty ghi hóa đơn 3935 thành 3955; phép ghép không dò số gần đúng |

Bài học: phần lớn lỗi bị phát hiện do người dùng hỏi hoặc do đào thêm, **không phải do có bước kiểm tự động**.

### 2.3. Tồn tại cần xử lý

1. KQ3 v7: sửa GT07 và các chỉ tiêu liên quan; đưa phát hiện công nợ, nhập kho vào; sửa ghi chú TN17 đã lỗi thời.
2. Quy tắc Q12 yêu cầu kiểm lại 10 phát hiện điểm cao từ dữ liệu gốc trước khi giao. Lần kiểm gần nhất là trước v4, **chưa làm cho v6**.
3. Hai bộ kết quả: bộ ở `4. KET QUA PHAN TICH` (v1 đến v4) và bộ ở brain (v2, KQ3 đến v6). Ví dụ số nhà cung cấp 188 so 180, trạng thái bất thường 26 so 18, Top-5 64,73% so 65,73%. Chưa phân tích nguyên nhân chênh; cần chọn một bộ chính thức.
4. HĐ 829 chưa có giá trị; HD05 chưa tính; cột W (số thuế truy thu) chưa tính; ngưỡng K8 còn tạm.
5. Họ tên, CCCD người lao động chưa che theo quy tắc của bộ mẫu.
6. Khoảng 150 tệp script nằm ở thư mục tạm của máy, **có thể bị xóa khi dọn máy**.
7. Còn thiếu từ công ty: sao kê ngân hàng, phụ lục giao dịch liên kết, tờ khai TNCN quý, định mức, biên bản kiểm kê.

## 3. Đối chiếu với skill, trợ lý, quy trình trong brain

### 3.1. Phân công theo quy trình `phan-tich-ho-so-thue-3-giai-doan`

| Bước | Trợ lý | Skill gắn | Thực tế phiên này | Khoảng trống |
|---|---|---|---|---|
| Lệnh 1 | thu-ho-so-kiem-ke (haiku) | to-chuc-ho-so, GĐ1 | Làm bằng script trực tiếp | Không có kiểm khớp dòng tổng bắt buộc |
| Chốt mức | truong-phong (sonnet) | phan-tich-ho-so-thue | Không gọi | Không có cổng duyệt trước GĐ2 |
| Chuẩn hóa | chuyen-vien-du-lieu-dau-vao (haiku) | gộp dữ liệu, lam-sach-cd1 | Script trực tiếp | Chưa có quy tắc hóa đơn bán hàng, số hóa đơn ghi nhầm |
| KQ2.1 | phan-tich-vien-cqt (haiku) | GĐ2, NCC, GTGT-TNDN, TNCN | Script trực tiếp | Nguyên tắc NCC mới chưa vào skill |
| KQ2.2 | phan-tich-vien-so-cty (haiku) | 511-632, XNT, công nợ | Script trực tiếp | Skill công nợ và XNT quá ngắn so với việc đã làm |
| KQ3 | phan-tich-vien-so-sach-dn (sonnet) | GĐ3 | Bộ dựng script | Không có trợ lý kiểm tra độc lập |
| Chốt | truong-phong | | Không gọi | Chưa thực hiện đủ Q12 |

Phiên này **không chạy qua workflow và trợ lý** mà tôi làm trực tiếp. Vì vậy chưa đánh giá được trợ lý nào làm tốt hay kém, và những cải tiến hôm nay không tự có ở lần chạy sau.

Các trợ lý chuyên đề (gtgt-tndn, ncc-hoa-don, kho-gia-thanh, doanh-thu-gia-von, cong-no-tien-mat, tncn) không nằm trong workflow 6 vai, nên vai trò dễ chồng lấn.

### 3.2. Mâu thuẫn và lỗi thời

| Vấn đề | Skill đang ghi | Thực tế hôm nay | Cần làm |
|---|---|---|---|
| Nguồn BCTC | Q3, T7: chỉ dùng bản cơ quan thuế (chốt 19/10) | Bạn chỉ định bản công ty ký 15/09/2026 | Chốt: ngoại lệ có điều kiện hay đổi quy tắc |
| So nhà cung cấp | Skill NCC (chốt 11/11): F0 gồm cả danh sách Công an; có xét F1 | Bạn chốt: mua vào chỉ so sheet F0 | **Quan trọng**: theo cách cũ, có nhà cung cấp trong danh sách Công an (ví dụ TM Grow) thuộc diện xét; theo cách mới không có phát hiện |
| Căn cứ quản lý rủi ro | `quan-ly-rui-ro-tuan-thu-thue` dẫn TT 31/2021 | Theo nguồn tìm được, TT 94/2026/TT-BTC thay thế từ 01/7/2026 | Rà và cập nhật |
| Quy trình kiểm tra | Chưa thấy skill nhắc | Theo nguồn tìm được, QĐ 1161/QĐ-CT thay QĐ 970 từ 14/8/2026 | Đối chiếu văn bản gốc, bổ sung |
| Đầu ra công nợ | Skill công nợ còn nói "Master 8 sheet" | Workflow đã từ chối mẫu này | Sửa skill |
| Đồng bộ | 14 skill ở brain khác bản dùng chung; có tệp `conflict-remote` | | Chọn một bản gốc, dọn tệp xung đột |

### 3.3. Kỹ thuật đã làm nhưng chưa có trong skill
Ghép đối tượng theo mã số thuế, đuôi mã, bí danh; công nợ theo số dư gộp và từng đối tượng; hoàn tiền hai chiều; nhập kho so sổ mua hàng; dò hóa đơn ghi nhầm số; hóa đơn chỉ có tổng thanh toán; trạng thái đăng ký thuế theo ngày.

Trong skill `phan-tich-ho-so-thue` đã có sẵn một ứng dụng Python (đọc hóa đơn, BCTC, chấm điểm) và bản `.exe`, nhưng hôm nay không dùng. Nên quyết định: nâng cấp ứng dụng này hoặc bỏ, tránh hai mạch mã song song.

## 4. So sánh với bên ngoài

| Hướng | Ưu điểm so với cách đang làm | Nhược điểm hoặc giới hạn |
|---|---|---|
| Hệ thống của ngành (TPR, cảnh báo hệ số K, đối chiếu tờ khai với hóa đơn) | Dữ liệu toàn ngành, thấy được chuỗi mua bán; là căn cứ chính thức | Chủ yếu sàng lọc; không đi sâu vào sổ kế toán của từng doanh nghiệp |
| Phần mềm kế toán (MISA đối chiếu tờ khai với hóa đơn) | Ổn định, thao tác nhanh | Thiết kế cho doanh nghiệp tự soát, không cho kiểm tra thuế |
| Công cụ kiểm toán dữ liệu (KNIME, TeamMate, tương tự) | Quy trình kéo thả, chạy lại được, có sẵn phép thử bút toán, hóa đơn trùng, Benford | Phải học và cấu hình theo mẫu Việt Nam; TeamMate trả phí |
| Thư viện mở (`benford_py`, `splink`) | Phép thử và ghép đối tượng đã được kiểm chứng rộng | Chỉ giải một phần; Benford yếu với số hóa đơn; splink thừa nếu đã có mã số thuế |
| Nghiên cứu về trợ lý AI trong tài chính (AUDITFLOW, DFAH) | Khuyến nghị: AI chọn chỗ cần xem, **mã tính toán cố định quyết định số**; đo riêng độ đúng và độ lặp lại | Bài nghiên cứu, chưa phải sản phẩm dùng ngay |
| Thực hành Agent Skills của Anthropic | Skill ngắn, kèm script chạy được, có bộ kiểm thử trước khi sửa hướng dẫn | Cần công duy trì |
| OECD, quản lý thuế các nước | Kết quả máy gắn cờ phải có người rà; giải thích được, người nộp thuế phản hồi được | Nguyên tắc, không phải công cụ |

Tôi **không tìm thấy** công cụ mã nguồn mở nào tải và đối chiếu hóa đơn điện tử Việt Nam cho kiểm tra thuế trong lần tìm này. Điều đó không có nghĩa là không tồn tại.

### Ưu, nhược của cách Javis đang làm
**Ưu:** đúng mẫu biểu nội bộ; đọc được nhiều loại tệp; đổi nguyên tắc nhanh theo ý cán bộ; đào sâu được đến từng chứng từ.

**Nhược:** kết quả phụ thuộc phiên làm việc; thiếu kiểm thử tự động; nguyên tắc nằm rải rác ở skill, bộ nhớ và lời dặn; sửa tệp tại chỗ nhiều lần nên khó truy thay đổi ở KQ1, KQ2.

**Bảo mật:** dữ liệu người nộp thuế và người lao động đang được xử lý qua mô hình AI trên đám mây. Nên xác nhận việc này phù hợp quy định bảo mật thông tin của cơ quan trước khi mở rộng.

## 5. Gợi ý cải thiện

### Đợt 1: trước khi dùng kết quả Thành Sen (1-2 ngày)
1. Lập KQ3 v7 và kiểm lại 10 phát hiện điểm cao từ chứng từ gốc.
2. Chốt hai mâu thuẫn: nguồn BCTC, cách so nhà cung cấp.
3. Chọn một bộ kết quả chính thức; chuyển bộ còn lại vào `sao-luu`.
4. Lưu script đang dùng vào brain (không để ở thư mục tạm).

### Đợt 2: biến việc đã làm thành quy trình lặp lại (1-3 tuần)
5. Gom script thành vài lệnh cố định: `nap` (chuẩn hóa IN), `kiem` (cổng kiểm), `phan_tich`, `xuat`. Mỗi hồ sơ một tệp cấu hình: MST, kỳ, đường dẫn, nguyên tắc, bí danh.
6. **Cổng kiểm tự động**, sai thì dừng:
   - tổng từng bảng khớp dòng tổng nguồn;
   - hóa đơn theo quý khớp tờ khai, hoặc liệt kê chênh;
   - công nợ chi tiết khớp sổ cái và BCTC; nhập kho khớp TK 152;
   - đếm hóa đơn giá trị 0, đối tượng không ghép được, số hóa đơn gần giống;
   - không có ô lỗi công thức.
7. Dùng Thành Sen đã rà soát làm **hồ sơ mẫu để thử lại** mỗi khi sửa skill hoặc script.
8. Lập một **sổ nguyên tắc** duy nhất (ngày chốt, người chốt, phạm vi), skill chỉ dẫn tới sổ này.
9. Bổ sung skill: công nợ theo đối tượng, nhập kho so mua hàng, ghép đối tượng; rút gọn mô tả, gắn script vào skill.
10. Thêm vai **kiểm tra độc lập** trước khi chốt; xem lại việc dùng mô hình nhỏ (haiku) cho bước tính toán, so thử trên hồ sơ mẫu rồi quyết định.

### Đợt 3: nâng chất lượng phân tích (khi đợt 2 đã ổn)
11. Kho dữ liệu chuẩn cho mỗi hồ sơ (ví dụ DuckDB), Excel chỉ là đầu ra.
12. Chấm ưu tiên theo cả số tiền, độ chắc chắn và chất lượng bằng chứng; ghi rõ giải thích hợp pháp có thể có.
13. Phép thử bổ sung: hóa đơn trùng, bút toán cuối kỳ, Benford trên số tiền.
14. Cập nhật căn cứ pháp lý theo TT 94/2026, QĐ 1161 sau khi đọc văn bản gốc.
15. Đo hiệu quả: thời gian mỗi hồ sơ, số cờ sai, tỷ lệ phát hiện được chấp nhận sau giải trình.

## Nguồn tham khảo
Chủ yếu là bài phân tích, tóm tắt; cần đối chiếu văn bản gốc trước khi viện dẫn.

- [Thông tư 94/2026/TT-BTC, toàn văn đăng lại](https://fast.com.vn/toan-van-thong-tu-94-2026-tt-btc/)
- [Chuyển sang quản lý tuân thủ và rủi ro, Thời báo Tài chính](https://thoibaotaichinhvietnam.vn/chuyen-tu-quan-ly-rui-ro-sang-quan-ly-tuan-thu-va-quan-ly-rui-ro-trong-quan-ly-thue-200827.html)
- [Quy trình kiểm tra thuế theo QĐ 1161/QĐ-CT, Crowe](https://www.crowe.com/vn/vi-vn/news/new-tax-inspection-procedure-under-decision-1161)
- [Nhận diện sớm rủi ro từ dữ liệu hóa đơn điện tử](https://thuehaiquan.tapchikinhtetaichinh.vn/nhan-dien-som-rui-ro-thue-tu-du-lieu-hoa-don-dien-tu-163463.html)
- [MISA: đối chiếu tờ khai với hóa đơn](https://helpact.misa.vn/kb/doi-chieu-doanh-thu-tren-to-khai-thue-voi-du-lieu-hoa-don-tu-tong-cuc-thue/)
- [KNIME audit analytics](https://www.knime.com/solutions/audit-analytics-for-enterprises)
- [TeamMate Analytics](https://www.wolterskluwer.com/en/solutions/teammate/teammate-analytics/features)
- [benford_py](https://www.github.com/milcent/benford_py)
- [splink](https://pypi.org/pypi/splink/)
- [AUDITFLOW](https://arxiv.org/pdf/2606.03031)
- [Replayable Financial Agents (DFAH)](https://arxiv.org/html/2601.15322)
- [Anthropic: Agent Skills](https://www.anthropic.com/engineering/equipping-agents-for-the-real-world-with-agent-skills)
- [OECD Tax Administration 2025](https://www.oecd.org/en/publications/tax-administration-2025_cc015ce8-en.html)
