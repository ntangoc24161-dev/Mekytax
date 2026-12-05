# Javis Index (tầng vận hành)

> Tự sinh từ file - ĐỪNG sửa tay. Chỉ mục mọi năng lực của Javis trong brain này để bất kỳ AI/engine đọc 1 chỗ là hiểu Javis làm được gì. Song song `wiki/index.md` (tri thức).

**Tổng quan:** 16 agents · 45 skills · 1 workflows (1 bật) · 0 loops (0 bật) · 31 plugins (30 chạy)

## Agents
- **Chuyên viên công nợ và tiền mặt** (`chuyen-vien-cong-no-tien-mat`) - Quét chi tiền mặt 111, cụm HĐ cùng ngày, công nợ 131/331, sao kê 112. Ngưỡng K5 dùng >=. · skills: phan-tich-cong-no-tien-mat · tags: Tài chính
- **Chuyên viên doanh thu giá vốn** (`chuyen-vien-doanh-thu-gia-von`) - Đối chiếu sổ 511 với 632 theo khóa HĐ/ngày/mặt hàng, lãi gộp, bán dưới giá (K4). · skills: doi-chieu-511-632 · tags: Tài chính
- **chuyen-vien-du-lieu-dau-vao** (`chuyen-vien-du-lieu-dau-vao`) - 
- **Chuyên viên GTGT-TNDN** (`chuyen-vien-gtgt-tndn`) - Đối chiếu bảng kê, tờ khai GTGT, QTT TNDN, HĐĐT theo 2 sheet chuẩn CBRR, bóc nguyên nhân trọng yếu. · skills: doi-chieu-gtgt-tndn-cbrr · tags: Tài chính
- **Chuyên viên kho và giá thành** (`chuyen-vien-kho-gia-thanh`) - Đối chiếu XNT 152/155/156 với BCTC, xuất kho với 632, bóc giá thành/định mức, giải tỏa TC3 và TC28. · skills: phan-tich-xnt-kho, phan-tich-gia-thanh-dinh-muc · tags: Tài chính
- **Chuyên viên NCC và hóa đơn** (`chuyen-vien-ncc-hoa-don`) - Đối chiếu 100% NCC với sheet F0 và danh bạ; tra NNT với F0, F1, Công an (N03). · skills: doi-chieu-ncc-mua-vao-rui-ro, tong-hop-ben-mua-tu-so-cvcbrr · tags: Tài chính
- **Chuyên viên TNCN** (`chuyen-vien-tncn`) - Tổng hợp QTT TNCN, danh sách NLĐ, đối chiếu đa nguồn TC22/TC23, trùng CCCD. · skills: tong-hop-tncn-da-nguon, loai-luong-chu-dntn-tnhh-mtv · tags: Tài chính
- **Javis Core** (`javis-core`) - Trợ lý hệ thống nhận báo cáo và hỗ trợ công việc trong brain này.
- **Khai thác dữ liệu hồ sơ** (`khai-thac-du-lieu-ho-so`) - trợ lý hỗ trợ - xuất bảng kê tiêu chí cung cấp và đối chiếu số liệu thuế khi công văn hoặc soạn thảo cần bằng chứng · skills: xuat-danh-sach-ho-so-ca, doi-chieu-ncc-mua-vao-rui-ro, phan-tich-cong-no-tien-mat, phan-tich-ho-so-thue, giai-doan-1-kiem-ke-danh-gia, giai-doan-2-phan-tich-du-lieu-co-quan-thue, giai-doan-3-hoan-chinh-ho-so · tags: Tài chính
- **Kiểm tra độc lập** (`kiem-tra-doc-lap`) - Kiểm bộ kết quả trước khi giao bằng cổng kiểm và dò lại phát hiện điểm cao từ tệp gốc; không sửa số. · model sonnet · skills: kiem-tra-cong-ho-so, phan-tich-ho-so-thue · tags: Tài chính
- **phan-tich-vien-cqt** (`phan-tich-vien-cqt`) - 
- **phan-tich-vien-so-cty** (`phan-tich-vien-so-cty`) - 
- **phan-tich-vien-so-sach-dn** (`phan-tich-vien-so-sach-dn`) - 
- **Pháp chế & chính sách thuế** (`phap-che-chinh-sach-thue`) - trợ lý hỗ trợ - trả lời câu hỏi luật/chính sách có trích dẫn điều khoản khi Điều phối hoặc Soạn thảo vướng căn cứ · skills: thue-gtgt, thue-tncn, thue-tndn, loai-luong-chu-dntn-tnhh-mtv, hoa-don-dien-tu, luat-quan-ly-thue, xu-ly-rui-ro-thue-hoa-don, xu-phat-vphc-thue-hoa-don, quy-trinh-hoan-thue, quy-trinh-kiem-tra-thue, huong-dan-kiem-tra-chuyen-de, kiem-tra-thue-thuong-mai-dien-tu, luat-thuong-mai-dien-tu, quy-che-phoi-hop-kiem-tra-thue, luat-phong-chong-tham-nhung, giam-thue-tndn, khau-hao-tscđ · tags: Tài chính
- **thu-ho-so-kiem-ke** (`thu-ho-so-kiem-ke`) - 
- **truong-phong-phan-tich-ho-so** (`truong-phong-phan-tich-ho-so`) - 

## Skills
### AI
- **Ingest Source** (`ingest-source`) - Tiêu hoá một source thô vào Second Brain, chưng cất thành tri thức wiki tích luỹ.
- **Javis Builder** (`javis-builder`) - Tạo hoặc sửa năng lực của Javis: agent, skill, workflow, loop, plugin. Kèm mẫu file chuẩn và luật chống trùng.
- **Lint Wiki** (`lint-wiki`) - Rà soát sức khoẻ wiki của Second Brain, trả về danh sách vấn đề. Không tự sửa hàng loạt.
- **Notes** (`notes`) - Lưu tin nhắn hiện tại nguyên văn vào sources/ (kèm ảnh), tự chưng cất lên wiki nếu note đáng.
- **Query Wiki** (`query-wiki`) - Khai thác tri thức trong Second Brain: tổng hợp, so sánh, giả thuyết. Trả lời có trích dẫn.
### Marketing
- **HTML sang Webcake** (`html-to-webcake`) · [TẮT] - Chuyển trang HTML thành file .pke mở được trong trình dựng Webcake, giữ đúng màu, cỡ chữ, ảnh và bố cục của bản gốc.
### Năng suất
- **Đọc PDF và OCR** (`doc-ocr`) - Đọc nội dung PDF hoặc ảnh scan, kể cả file chưa OCR: dùng kết quả có sẵn, hoặc OCR file mới rồi đọc.
- **PaddleOCR** (`paddleocr`) - OCR ảnh và PDF bằng PaddleOCR qua MCP (tool ocr). Bảng/layout: đổi model PP-StructureV3.
- **PDF sang Markdown** (`pdf-sang-md`) - Chuyển PDF/ảnh scan thành file Markdown (.md) cho Second Brain, giữ heading/bảng, lọc header/footer.
- **Trạm tài liệu** (`tram-tai-lieu`) - Chuyển PDF/ảnh scan ra Word, Excel, TXT, PDF tìm kiếm được; xoay/ghép/tách trang; so chữ hai file; theo dõi thư mục.
- **Phân tích câu hỏi sinh đôi và Cheat Sheet ôn thi** (`phan-tich-cau-hoi-sinh-doi-cheat-sheet`) · [TẮT] - Phân tích câu hỏi sinh đôi, tìm keyword cốt lõi, bóc tách bẫy đáp án, lập Cheat Sheet mapping và tóm tắt siêu tốc < 300 từ dạng Word/Excel ôn thi.
- **Soạn thảo và chuẩn hóa văn bản hành chính** (`soan-thao-van-ban`) · [TẮT] - Dự thảo, rà soát thể thức 29 loại VB hành chính theo NĐ 30/2020, viết hoa, chữ ký số và ký hiệu trình ký TCS3.
- **Tiến trình supervisor tự động** (`tien-trinh-supervisor-tu-dong`) · [TẮT] - Supervisor tự động điều phối, giám sát chu trình giải đề khảo thí cuốn chiếu, tự phục hồi khi gián đoạn mạng và kiểm kê đến khi đủ mục tiêu.
- **Tra cứu và tải văn bản iOffice Đồng Nai** (`tra-cuu-ioffice-dong-nai`) · [TẮT] - Tự động đăng nhập VNPT iOffice Đồng Nai, tra cứu văn bản đến/đi theo trích yếu, ngày tháng và tải tệp đính kèm về máy tính.
### Security
- **Security Audit** (`security-audit`) - Rà soát bảo mật mã nguồn, API, dịch vụ: tìm lỗ hổng có bằng chứng, kiểm chứng độc lập từng lỗi, báo cáo kèm cách sửa. Từ Cloudflare.
### Tài chính
- **Chuẩn hóa sổ đầu vào** (`chuan-hoa-so-dau-vao`) - Sắp xếp sổ công ty gửi, lập tệp cấu hình, kiểm đọc, đối khớp; xử lý bố cục phần mềm mới trước Lệnh 1, 2.
- **Đối chiếu doanh thu 511 và giá vốn 632** (`doi-chieu-511-632`) - Đối chiếu sổ chi tiết TK 511 với TK 632 theo Tool_DC_511_632: khớp HĐ/ngày CT/mặt hàng, lãi gộp và bán dưới giá.
- **Đối chiếu tờ khai GTGT và TNDN chuẩn CBRR** (`doi-chieu-gtgt-tndn-cbrr`) - Đối chiếu Bảng kê - Tờ khai GTGT - Quyết toán TNDN - HĐĐT chuẩn 2 sheet CBRR, bóc tách nguyên nhân trọng yếu và xuất Excel.
- **Đối chiếu mặt hàng mua vào bán ra** (`doi-chieu-mat-hang-mua-ban`) - Đối chiếu mặt hàng mua-bán HĐĐT theo tiền, số lượng, đơn giá; lọc HĐ hủy, cắt kỳ chồng, bắt chuỗi trung gian.
- **Đối chiếu NCC mua vào với CVCBRR và danh bạ** (`doi-chieu-ncc-mua-vao-rui-ro`) - NCC mua vào so sheet F0 và danh bạ; tra NNT với F0, F1, Công an; ghi nguồn Bảng kê/HĐĐT/Chung; Bảng 2.3 theo kỳ.
- **Đối chiếu tỷ suất sinh lợi ngành** (`doi-chieu-ty-suat-sinh-loi`) - So tỷ suất lợi nhuận hoạt động trên doanh thu thuần với bảng ngành Đồng Nai để sàng lọc; không dùng để tính truy thu.
- **Giai đoạn 1 - Kiểm kê & Đánh giá hồ sơ thuế** (`giai-doan-1-kiem-ke-danh-gia`) - Kiểm kê manifest IN00-IN13, xác định mức hồ sơ A-E, rà soát khả năng chạy 80 quy tắc, xếp danh mục đề nghị DN bổ sung (KQ1).
- **Giai đoạn 2 - Phân tích dữ liệu cơ quan thuế** (`giai-doan-2-phan-tich-du-lieu-co-quan-thue`) - Phân tích 57 quy tắc thuế khi chưa có sổ DN: chuẩn hóa IN01-IN07/12, đối chiếu GTGT-TNDN-BCTC, 100% NCC rủi ro, phân loại Chắc/Sơ bộ (KQ2).
- **Giai đoạn 3 - Hoàn chỉnh hồ sơ & Sổ sách DN** (`giai-doan-3-hoan-chinh-ho-so`) - Hoàn chỉnh hồ sơ khi có sổ sách DN: 23 quy tắc GĐ3, chuỗi bằng chứng 5 mắt xích, Master 28 tiêu chí 7 cột, đề cương kiểm tra (KQ3).
- **Giảm thuế TNDN, TNCN, GTGT và thuế suất theo kỳ** (`giam-thue-tndn`) - Xác định đợt giảm, miễn thuế và thuế suất TNDN áp dụng cho từng năm 2020-2027 trước khi kiểm tờ khai.
- **Gộp hóa đơn mua vào bán ra** (`gop-hoa-don-mua-ban`) - Gộp hóa đơn mua vào/bán ra thành Excel 2 sheet, mỗi công ty 1 file; mini app HTML hoặc exe không cần admin.
- **Khấu hao tài sản cố định** (`khau-hao-tscđ`) - Kiểm TSCĐ, công cụ dụng cụ và chi phí khấu hao được trừ theo TT 45/2013, TT 96/2015, Luật 67/2025; bổ sung cho quy tắc TN20.
- **Cổng kiểm hồ sơ thuế** (`kiem-tra-cong-ho-so`) - Chạy cổng kiểm tự động trên tệp gốc và kết quả KQ trước khi giao: tổng, ghép hóa đơn, công nợ, kho, chuẩn vàng.
- **Làm sạch MST và hóa đơn CD1** (`lam-sach-cd1-mst-hoa-don`) - Chuẩn hóa MST, quét HĐ trùng, cụm cùng ngày 20tr/5tr, đối chiếu BKMV-HĐĐT-NKC 133 theo CD1 BT5-BT9.
- **Lập hồ sơ giải thể tại bàn** (`lap-ho-so-giai-the-tai-ban`) - Lập hồ sơ giải thể tại bàn từ folder NNT: nạp Bang tinh từ phôi chuẩn, bóc XML/HĐĐT, điền Word theo TB ngừng MST.
- **Loại lương chủ DNTN và chủ TNHH MTV** (`loai-luong-chu-dntn-tnhh-mtv`) - Xét loại lương chủ DNTN và chủ TNHH MTV kiêm GĐ; ghép TMS DIRNA/NAME_FIRS với 05-1; điền LOẠI LƯƠNG.
- **Mở hồ sơ TTKT** (`mo-ho-so-ttkt`) - Checklist mở hồ sơ TTKT: chọn đối tượng, đối chiếu BCTC-tờ khai-HĐĐT, GDLK, phân nhánh thiếu thuế/trốn thuế.
- **Chuẩn hóa Sổ nhật ký chung (NKC)** (`nhat-ky-chung-chuan-hoa`) - Chuẩn hóa sổ NKC từ .xls DN, kiểm đủ dòng và tổng Nợ/Có, cân chứng từ theo cặp đối ứng, gắn cờ bất thường, đối chiếu sổ cái.
- **Phân tích công nợ và tiền mặt** (`phan-tich-cong-no-tien-mat`) - Quét chi tiền mặt TK 111, cụm HĐ cùng ngày, công nợ 131/331 và sao kê ngân hàng 112.
- **Phân tích giá thành và định mức** (`phan-tich-gia-thanh-dinh-muc`) - Bóc giá thành 621/622/627 hoặc cơ cấu GV thương mại, khớp 632 với BCTC [02], giải tỏa TC28.
- **Phân tích hồ sơ kiểm tra thuế** (`phan-tich-ho-so-thue`) - Quy trình 1.4: 6 tệp KQ1.1-KQ3, 80 quy tắc; sao mẫu rồi điền; KQ2 chỉ số liệu, kết luận chỉ ở KQ3.
- **Phân tích XNT kho** (`phan-tich-xnt-kho`) - Đối chiếu XNT kho 152/155/156 với BCTC HTK, xuất kho với giá vốn 632, giải tỏa TC3.
- **Tổ chức hồ sơ kiểm tra thuế** (`to-chuc-ho-so-kiem-tra-thue`) - Tổ chức thư mục hồ sơ kiểm tra thuế 4 bước, phân loại file, checklist đủ/thiếu A4, gom 1 nơi.
- **Tổng hợp bên mua từ sổ CVCBRR** (`tong-hop-ben-mua-tu-so-cvcbrr`) - Tổng hợp đơn vị bên mua từ sổ CVCBRR: xuất Chi_tiet theo ngày CV và Tong_hop theo MST mua.
- **Tổng hợp đầu vào HĐĐT, bảng kê và NLĐ** (`tong-hop-dau-vao-hddt-bang-ke-nld`) - Gộp HĐĐT portal, bảng kê NNT (lọc Tổng cộng) và NLĐ QTT TNCN thành file mẫu 02, không trộn nguồn.
- **Tổng hợp hóa đơn và bảng kê 4 sheet** (`tong-hop-hddt-bang-ke-4-sheet`) - Tổng hợp HĐĐT và bảng kê theo 3 giai đoạn: tạo 2 sheet HĐĐT + tổng hợp đối tác, cập nhật bảng kê và phân loại nguồn, bổ sung trạng thái & rủi ro.
- **Tổng hợp TNCN và tra cứu đa nguồn** (`tong-hop-tncn-da-nguon`) - Tổng hợp QTT TNCN, tờ khai quý, danh sách NLĐ và tra cứu đa nguồn; đối chiếu TC22/TC23.
- **Quản lý rủi ro tuân thủ thuế** (`quan-ly-rui-ro-tuan-thu-thue`) · [TẮT] - QLRR tuân thủ thuế: Luật 108/2025, TT 31/2021, phân loại rủi ro, bộ chỉ số TCT, 5 bước xử lý rủi ro.
- **Trả lời công văn Công an** (`tra-loi-cong-van`) · [TẮT] - Dự thảo công văn phúc đáp và tờ trình phê duyệt cung cấp hồ sơ cho cơ quan Công an theo quy chuẩn thể thức và dữ liệu quản lý thuế.
- **Xử phạt vi phạm hành chính về thuế và hóa đơn** (`xu-phat-vphc-thue-hoa-don`) · [TẮT] - Xử phạt VPHC thuế và hóa đơn: NĐ 125, NĐ 310, NĐ 291, NĐ 68: sai thời điểm, không lập HĐ, trốn thuế, trao đổi thông tin QT, xử lý DN 03-06.

## Workflows
- **Phân tích hồ sơ thuế 3 giai đoạn** (`phan-tich-ho-so-thue-3-giai-doan`) - active · 10 bước [chuyen-vien-du-lieu-dau-vao -> thu-ho-so-kiem-ke -> truong-phong-phan-tich-ho-so -> chuyen-vien-du-lieu-dau-vao -> phan-tich-vien-cqt -> phan-tich-vien-so-cty -> phan-tich-vien-so-sach-dn -> phan-tich-vien-so-sach-dn -> kiem-tra-doc-lap -> truong-phong-phan-tich-ho-so] · Chuẩn hóa, Lệnh 1-3, bóc tách và bản gửi, kiểm tra độc lập, chép kết quả; mỗi bước gọi script có sẵn.

## Loops
_(chưa có)_

## Plugins (tool/hook native cho mọi engine)
- **Thời gian & ngày** (`datetime-vn`) - bundled/chạy · tools: javis_now, javis_date_add · Xem ngày giờ hiện tại theo múi giờ chọn ở Cài đặt và tính ngày tương đối (mai, mốt, N ngày nữa, tuần trước). Thuần stdlib, chỉ đọc, không cần mạng.
- **Điều khiển app trên máy** (`desktop-apps`) - bundled/chạy · tools: javis_app_list, javis_app_open, javis_app_close · Mở, đóng và liệt kê ứng dụng trên CHÍNH MÁY đang chạy Javis (Windows, macOS, Linux có màn hình) theo lời người dùng, ví dụ "mở Chrome", "tắt Excel", "đang mở app nào". Tự chặn và nói rõ khi Javis chạy trong Docker trên máy chủ, vì khi đó máy chạy Javis không phải máy của người dùng.
- **Tạo và xem ảnh (ChatGPT)** (`image-chatgpt`) - bundled/chạy · tools: javis_generate_image, javis_describe_image · Tạo ảnh từ mô tả bằng GÓI ChatGPT đang đăng nhập (OAuth) - không cần OpenAI API key. Dùng Codex Responses API + tool image_generation (gpt-image-2). Ảnh lưu vào attachments/ của vault để nhúng thẳng vào chat. Kèm tool XEM ảnh, để ChatGPT nhìn ảnh trong brain rồi tả lại bằng chữ, để cả engine không tự xem được ảnh (OpenRouter, Gemini API...) cũng biết trong ảnh có gì. Cần đã kết nối ChatGPT ở trang Model.
- **Trả lời khách từ Hội thoại** (`inbox-reply`) - bundled/chạy · tools: inbox_find, inbox_reply · Tìm hội thoại khách trên trang Hội thoại và gửi tin trả lời, ảnh hay file trong brain ngay vào đó, đúng kênh của cuộc chat (Messenger, Instagram, Telegram, Zalo...), như chủ gửi ở Hộp thư.
- **Đấu thêm MCP** (`javis-connect`) - bundled/chạy · tools: javis_add_mcp · Đấu một MCP server vào kho Kết nối của Javis ngay từ chat, để nó HIỆN ra trang Kết nối như mọi tài khoản khác. Trước tool này Javis chỉ còn đường `claude mcp add` - thứ rơi vào config riêng của Claude Code, không bộ não nào khác thấy và người dùng cũng không thấy trên trang Kết nối.
- **Tên và phong cách của Javis Core** (`javis-core-name`) - bundled/chạy · tools: javis_core_name · Cho người dùng đặt tên riêng và phong cách nói chuyện cho Javis Core của brain này, ngay trong chat. Tên hiện trên trang Cộng sự. Chỉ phiên của chủ thấy tool này.
- **GitHub trong khung chat** (`javis-github`) - bundled/chạy · tools: javis_github · Xem trạng thái repo GitHub của khung chat (nhánh, PR, CI, merge), xếp việc kế tiếp để Javis tự làm khi PR hiện tại đã merge xong, và review chéo PR khi người dùng yêu cầu.
- **Mục tiêu (Hệ thống cộng hưởng)** (`javis-goal`) - bundled/chạy · tools: javis_goal, javis_submit_deliverable · Cho bộ não tự lập một mục tiêu bền khi người dùng giao việc cần theo đuổi sau lượt chat, hoặc cập nhật mục tiêu đang mở khi người dùng bổ sung ý. Host kiểm đề xuất theo SMART và lưu có revision. Chỉ hiện ở brain đã bật Hệ thống cộng hưởng.
- **Tự cải tiến theo yêu cầu** (`javis-improve`) - bundled/chạy · tools: javis_improve · Khi chủ yêu cầu, Javis hay một trợ lý tự sửa chính nó và brain (trợ lý, skill, workflow, vòng lặp, bộ nhớ) có sao lưu và hoàn tác, sửa mã nguồn Javis qua GitHub. Không tự cập nhật, lên bản mới do chủ bấm ở trang Cập nhật. Chỉ phiên của chủ thấy tool này.
- **Việc chạy nền** (`javis-job`) - bundled/chạy · tools: javis_job · Theo dõi lệnh chạy ngầm engine bỏ lại (render, build, tải về). Dặn trước "xong thì làm tiếp gì", xem việc đang chạy, dừng một việc. Xong là Javis tự báo về đúng khung chat và tự làm tiếp.
- **Cookies** (`javis-login`) - bundled/chạy · tools: javis_login · Mở trang web cần đăng nhập bằng phiên chủ đã cất ở trang Cookies, đọc hoặc bấm và điền form trong trình duyệt. Không bao giờ trả cookie.
- **Trí nhớ qua chat** (`javis-memory`) - bundled/chạy · tools: javis_memory · Cho Javis xem, sửa, quên ghi nhớ của brain, bật tắt việc lưu ghi nhớ mới, sửa hồ sơ chung và thu hồi bài học của trợ lý khi người dùng nhắn. Thay cho các danh sách trí nhớ và bài học từng nằm ở cột Cài đặt. Chỉ phiên của chủ thấy tool này.
- **Việc của tôi và thói quen** (`javis-mine`) - bundled/chạy · tools: javis_mytask · Thêm, sửa, xoá việc, lịch hẹn và thói quen trong tab Của tôi trên trang Nhiệm vụ (đổi việc lặp thành lịch hẹn, đổi giờ, đổi lặp, bỏ qua một lần), xem lịch và tích xong khi người dùng báo đã làm, ngay từ chat.
- **Chỉ huy thông báo** (`javis-notify`) - bundled/chạy · tools: javis_notify · Xem và đổi thông báo nào được báo. Mỗi nhóm thông báo có một chế độ (tất cả, đáng chú ý trở lên, chỉ tin khẩn, tắt); lọc hoặc luôn báo một loại tin; hoàn tác thay đổi của Javis Core.
- **Tạo plugin qua chat** (`javis-plugin`) - bundled/chạy · tools: javis_plugin · Cho Javis tạo, đọc và sửa plugin của người dùng ngay tại chỗ khi được nhờ trong chat, không phải tải file zip về rồi tải lên lại. Plugin mới hoặc vừa đổi mã luôn nằm TẮT, chủ đọc mã rồi tự bật ở trang Plugins. Chỉ phiên của chủ thấy tool này.
- **Project tự học** (`javis-project`) - bundled/chạy · tools: javis_project · Cho Javis tự ghi điều học được về một project trong lúc làm việc, tự gắn file và link kèm mô tả một dòng cho project, cộng sự hay nhóm, và sửa hướng dẫn riêng của project khi người dùng bảo. Chỉ phiên của chủ thấy tool này.
- **Bộ phán xử của bot nhóm** (`javis-reply-policy`) - bundled/chạy · tools: javis_reply_policy, javis_reply_policy_tune · Cho Javis đọc số liệu bộ phán xử (bot nói hay im trong nhóm, vì sao, bị chấm sai ở đâu) và chỉnh nó khi chủ nhờ, rồi hoàn lại được. Chỉ phiên của chủ thấy hai tool này, bot chăm khách không bao giờ thấy.
- **Đặt việc định kỳ & nhắc hẹn** (`javis-schedule`) - bundled/chạy · tools: javis_schedule · Tạo/liệt kê/huỷ việc chạy định kỳ và nhắc hẹn ngay từ chat. Tự chọn kho - việc lặp và bền thì ghi Javis/loops/<slug>.md để sửa được trong Obsidian; nhắc một lần hoặc lịch cron thì vào kho nhắc hẹn (đã có sẵn cron 5 trường). Thay cho việc gõ YAML tay hoặc curl.
- **Giao việc Kanban** (`javis-task`) - bundled/chạy · tools: javis_task · Giao một việc nền vào hàng đợi Kanban và xem việc đang chạy tới đâu, ngay từ chat. Trước tool này chỉ engine chạy được lệnh máy (Claude Code, Codex) mới giao việc được, vì đường duy nhất là curl POST /kanban/task - năm engine API đứng ngoài.
- **Quản lý nhóm chat** (`javis-team`) - bundled/chạy · tools: javis_team · Tạo, sửa, lưu trữ và xoá nhóm chat, thêm bớt trợ lý, chọn trưởng nhóm, tạo trợ lý mới với model riêng rồi ghép vào nhóm, ngay từ chat và trên mọi engine. Trước tool này phải vào trang Nhóm bấm tay, hoặc điều khiển trình duyệt.
- **Việc nền tự điều chỉnh** (`javis-tune`) - bundled/chạy · tools: javis_tune · Cho Javis xem và chỉnh cách việc nền tự chọn model theo lời người dùng trong chat (tiết kiệm token, làm cho chắc, việc này làm sai). Chỉ phiên của chủ thấy tool này.
- **Điều khiển dashboard** (`javis-ui`) - bundled/chạy · tools: javis_ui · Mở trang, mở file trong brain, mở một việc Kanban hoặc cuộn khung chat trên dashboard đang mở, theo lời người dùng nói hoặc gõ. Dashboard xác nhận đã làm xong ngay trong lượt; không có tab nào mở thì tool nói rõ.
- **Theo dõi trang web** (`javis-watch`) - bundled/chạy · tools: javis_watch · Canh một trang web theo lịch mà không tốn token - báo khi trang đổi, khi xuất hiện một cụm chữ hoặc khi có giá dưới ngưỡng (hiểu 1.250.000đ, 1,5 triệu, 250k, $20). Chỉ gọi AI khi bật tóm tắt.
- **Lịch sử quy trình** (`javis-workflow`) - bundled/chạy · tools: javis_workflow · Xem các lần chạy quy trình gần đây và kết quả từng lần, ngay từ chat. Trước tool này, chạy quy trình xong là kết quả mất, hỏi "quy trình chạy gần nhất ra sao" Javis không có gì để tra.
- **Kiểm tra Messenger** (`messenger-health`) - bundled/chạy · tools: messenger_check, messenger_repair · Rà kết nối bot Messenger của từng Fanpage (token Trang, quyền, webhook, Trang gắn app, bot đang trực) và sửa tự động phần webhook khi bot im lặng.
- **Meta Ads (Graph API)** (`meta-ads-graph`) - bundled/chạy · tools: meta_ads_accounts, meta_ads_insights, meta_ads_campaigns, meta_ads_get · Đọc số liệu quảng cáo Facebook/Instagram (tài khoản ads, chiến dịch, hiệu suất) qua Graph API, dùng token của kết nối "Meta Ads (tự tạo app)". CHỈ ĐỌC, không tiêu tiền.
- **Facebook Trang (Graph API)** (`meta-pages-graph`) - bundled/chạy · tools: fb_pages_list, fb_page_posts, fb_page_comments, fb_page_scheduled, fb_page_insights, fb_page_ig_posts, fb_page_post, fb_page_photo, fb_page_album, fb_page_video, fb_page_edit, fb_page_delete, fb_page_reply · Quản lý Trang/Fanpage Facebook qua Graph API - liệt kê Trang, đọc bài kèm lượt share, bình luận, cảm xúc, đọc bình luận, bài đang chờ đăng, số liệu Trang/bài và bài Instagram của Trang kèm like, bình luận, lượt lưu, lượt share (chỉ đọc), đăng hoặc hẹn giờ bài/ảnh/album, đăng video, sửa chữ, xoá bài và trả lời bình luận (toàn quyền). Dùng Fanpage đã nối ở thẻ Facebook Messenger (trang Kết nối), hoặc kết nối "Facebook Trang" trong Kho nếu có.
- **Nhật ký dùng tool** (`tool-audit`) - bundled/tắt · tools: javis_tool_stats · hooks: post_tool_call · Đếm số lần MỖI tool được engine gọi (qua hook post_tool_call) và cho xem thống kê tool hay dùng. Đây là ví dụ minh hoạ cơ chế HOOK của plugin. Mặc định TẮT - bật qua POST /plugins/toggle (slug=tool-audit) để thử.
- **Tin thoại** (`voice-note`) - bundled/chạy · tools: javis_voice_note · Javis ghi một đoạn nói ngắn (tối đa 1000 ký tự) thành file mp3 trong attachments/voice/ rồi nhúng vào câu trả lời. Khung chat hiện trình phát, Telegram nhận file âm thanh. Dùng giọng Edge miễn phí theo ngôn ngữ của câu.
- **Đọc video YouTube** (`youtube-read`) - bundled/chạy · tools: javis_youtube_read · Đọc lời thoại (phụ đề) của video YouTube từ link để tóm tắt. Tự đổi qua 6 kiểu trình phát rồi tới yt-dlp khi YouTube chặn máy chủ. Không cần đăng nhập, không cần API key.
- **Zalo mở rộng - gửi ảnh và file, nhóm, đọc ảnh, kết bạn** (`zalo-extras`) - pack/chạy · tools: zalo_send_image, zalo_group_members, zalo_send_mention, zalo_create_note, zalo_list_notes, zalo_edit_note, zalo_create_reminder, zalo_create_poll, zalo_read_images, zalo_find_user, zalo_find_phones, zalo_search_friends, zalo_friend_status, zalo_friend_requests, zalo_sent_friend_requests, zalo_add_friend, zalo_accept_friend, zalo_reject_friend, zalo_undo_friend_request, zalo_friend_aliases, zalo_set_friend_alias, zalo_remove_friend_alias · Mọi công cụ Zalo mà MCP chuẩn còn thiếu, gom trong một plugin, bằng chính tài khoản đã quét QR ở trang Kết nối. Gửi ảnh và file kèm lời nhắn. Trong nhóm - tag đúng người (nói tên, Javis tự tìm ID Zalo thật), liệt kê thành viên, tạo, đọc và sửa ghi chú (giữ nguyên ghim), nhắc hẹn, poll. Đọc ảnh người ta gửi (lưu vào attachments/zalo/ của brain, engine không tự xem được ảnh thì nhận lời tả của ChatGPT trên gói đang đăng nhập). Kết bạn - tìm người theo số điện thoại hay username, tìm trong bạn bè theo tên, xem lời mời chờ duyệt và đã gửi, gửi, nhận, từ chối, rút lại lời mời, đổi tên gợi nhớ. Mỗi tool giữ mức quyền riêng - đọc chạy ở mọi mức, lưu ảnh vào brain cần mức Ghi, gửi hay đổi gì trên Zalo cần Toàn quyền.

## Cờ sức khoẻ
- Agent chưa workflow nào dùng: chuyen-vien-cong-no-tien-mat, chuyen-vien-doanh-thu-gia-von, chuyen-vien-gtgt-tndn, chuyen-vien-kho-gia-thanh, chuyen-vien-ncc-hoa-don, chuyen-vien-tncn, javis-core, khai-thac-du-lieu-ho-so, phap-che-chinh-sach-thue
- Skill đang tắt: html-to-webcake, phan-tich-cau-hoi-sinh-doi-cheat-sheet, quan-ly-rui-ro-tuan-thu-thue, soan-thao-van-ban, tien-trinh-supervisor-tu-dong, tra-cuu-ioffice-dong-nai, tra-loi-cong-van, xu-phat-vphc-thue-hoa-don
