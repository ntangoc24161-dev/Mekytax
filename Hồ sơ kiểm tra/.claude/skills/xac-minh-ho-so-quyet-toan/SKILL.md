---
name: Xác minh hồ sơ quyết toán
description: Lập Hồ sơ xác minh: biên bản làm việc, công văn và tờ trình xác minh NCC, công văn và tờ trình xác minh TNCN nhiều nơi. Lọc NCC theo trạng thái MST.
group: Tài chính
---

# Xác minh hồ sơ quyết toán

Chuẩn hóa từ vụ Phát Hoàng Long (MST 3600974507, QĐKT 7592/QĐ-TCS3 ngày 17/11/2026). Mục tiêu: các vụ sau không phải nhắc lại các quy tắc đã chốt.

## Khi nào dùng
- "Làm hồ sơ xác minh cho công ty X", "lập công văn xác minh NCC", "xác minh TNCN nhiều nơi", "sửa hồ sơ xác minh".
- Chỉ dùng cho hồ sơ xác minh. Hồ sơ về/đi và biên bản kiểm tra dùng `ho-so-kiem-tra-ke-hoach`; điền số biên bản dùng `dien-bien-ban-tu-bang-tinh`; đối chiếu NCC rủi ro dùng `doi-chieu-ncc-mua-vao-rui-ro`; thể thức chung theo `soan-thao-van-ban`.

## Chuẩn bị (nguồn dữ liệu)
- Phôi: `Ho so xac.docx` (mẫu Phương Duy Khang, MST 3603380734) hoặc bản Phát Hoàng Long `0. BIEN BAN\Ho so xac minh.docx`. Hỏi user phôi nào nếu chưa rõ.
- NCC: dùng kết quả skill `tong-hop-hddt-bang-ke-4-sheet`, file `4. KET QUA PHAN TICH\Tong_hop_HDDT_BangKe_<MST>_<KY>.xlsx` (xem mục "3 bước đánh giá NCC" bên dưới). Chưa có file này thì chạy skill đó trước. KQ2.1/KQ3 và `Doi_chieu_NCC_mua_vao_CVCBRR_*.xlsx` chỉ để đối chiếu, không làm nguồn số tiền.
- TNCN: 4 file TMS `3.3\2022.XLSX` đến `2025.XLSX`.
- Thông tin vụ (trưởng đoàn, thành viên, giám đốc, kỳ, QĐKT): từ sổ `Danh sach kiem tra quyet toan pro.xlsm`, sheet `01_DA_BAN_HANH`.
- Trưởng đoàn, thành viên, giám đốc vụ mẫu: Nguyễn Thị Ánh Ngọc, Hồ Hoàng Sơn, Nguyễn Thị Ngọc Hải. Không dùng cho vụ khác.

## Quy trình
1. **Lọc NCC.** Làm đúng 3 bước đánh giá ở mục "3 bước đánh giá NCC" (nguồn: file tổng hợp HĐĐT-Bảng kê).
   - Loại: "NNT đang hoạt động", "NNT ngừng hoạt động đã hoàn thành thủ tục" và các NCC có **giá trị mua vào chưa thuế = 0** trên bảng kê công ty cung cấp.
   - Giữ: ngừng nhưng chưa hoàn thành thủ tục, tạm ngừng có thời hạn, không hoạt động tại địa chỉ, chờ xác minh tình trạng hoạt động tại địa chỉ (chỉ giữ khi giá trị mua vào chưa thuế trên bảng kê > 0).
   - Chi nhánh lấy theo trạng thái công ty mẹ (MST 10 số).
   - Điện lực tách MST gốc và chi nhánh.
   - NCC chưa xác định trạng thái, không MST, đối tác nước ngoài: báo lại user; vụ mẫu user chốt bỏ đối tác nước ngoài.
   - **Thống nhất số lượng 3 văn bản (chốt 08/12/2026):** Danh sách và số lượng công ty trên **Biên bản làm việc = Công văn xác minh NCC = Tờ trình xác minh NCC** (khớp 1-1). Các NCC do chính Thuế cơ sở 3 quản lý (`TP.Biên Hòa-TCS3 Đồng Nai`, mã CQT 7502) **VẪN đưa vào bảng yêu cầu xác minh trong Công văn** (phối hợp nội bộ qua `Nơi nhận: - Tổ QLDN 1,2;`, phần `Kính gửi:` chỉ ghi các cơ quan thuế ngoài địa bàn).
2. **Biên bản làm việc.** Bảng NCC kèm số tiền (> 0) và dòng Tổng cộng. Không có nhóm "hóa đơn Công ty đã thống nhất loại khỏi chi phí" (user đã bỏ). Bỏ các đơn vị có giá trị mua vào chưa thuế = 0 khỏi danh sách xác minh. Cuối biên bản chỉ chữ ký 2 bên, không thêm ô ký thành viên.
3. **Công văn hỗ trợ cung cấp thông tin NCC.** Danh sách công ty trong bảng **bằng đúng danh sách trên Tờ trình và Biên bản làm việc** (bao gồm cả các đơn vị do Thuế cơ sở 3 quản lý). `Kính gửi:` ghi các cơ quan thuế ngoài địa bàn quản lý MST của NCC; `Nơi nhận:` có `- Tổ QLDN 1,2;`. Trong câu dẫn trước bảng không ghi cụm "do Quý cơ quan quản lý" khi bảng có cả đơn vị thuộc TCS3. Bảng 5 cột: STT, MST, Tên công ty, CQT quản lý, Tình trạng hoạt động của MST. KHÔNG có cột số tiền.
4. **Tờ trình NCC.** Bảng liệt kê toàn bộ NCC thuộc diện xác minh, **bằng đúng số đơn vị trên Công văn và Biên bản làm việc**; không ghi câu tách riêng số đơn vị gửi công văn ngoài địa bàn và số đơn vị TCS3 tự tra cứu TMS.
5. **Công văn xác minh TNCN nhiều nơi.** Lấy dòng TMS có MST cơ quan chi trả khác công ty đang xét. Kính gửi cơ quan thuế quản lý công ty chi trả nơi khác. Chuẩn hóa chữ hoa/thường tên NLĐ (vd Thổ Quý, Đoàn Hoàng Út). Dòng cơ quan chi trả do TCS3 quản lý (vd Phan Thanh Sơn, H.Vĩnh Cửu-TCS3): giữ trong bảng, không thêm vào nơi nhận.
6. **Tờ trình TNCN.** Căn cứ phải có Luật QLT 108/2025/QH15 ngày 10/12/2025 (thay Luật 38/2019/QH14, không dùng nữa) và QĐKT của vụ; viện dẫn CV 3650/TCT-KTNB (15/8/2017) và CV 1229/TCT-KTNB (09/04/2018).
7. **Công văn cam kết doanh thu, chi phí, người lao động (tiền lương).** BẮT BUỘC có trong mọi bộ xác minh, lập luôn không hỏi lại.
   - Nguồn khối: phôi `templates/MAU CAM KET DOANH THU VA CHI PHI.docx`; hoặc khối trong `TONG HOP.docx` nếu có; hoặc bản vụ Phát Hoàng Long. Dò khối bằng chữ "V/v: Cam kết doanh thu, chi phí và tiền lương" (từ đoạn ngắt trang trước tiêu đề "CÔNG TY ... Số: ........./ĐKCP" đến hết bảng "Nơi nhận / GIÁM ĐỐC CÔNG TY"). Sao chép bằng `copy.deepcopy`.
   - Đặt ĐẦU bộ xác minh, ngay TRƯỚC Biên bản làm việc (chốt 15/12/2026, vụ Thanh Thanh Phương). Thứ tự bộ: công văn cam kết, Biên bản làm việc, công văn NCC, tờ trình NCC, rồi phần TNCN. Không tạo file riêng. Khi dời trong TONG HOP: chèn khối sau đoạn ngắt section trước đó, thêm đoạn ngắt section mang bản sao `sectPr` cấp body sau khối cam kết, bỏ đoạn trống `sectPr` cũ để không sinh trang trắng; đếm trang lại trên bản copy.
   - Thay đúng vụ: tên công ty, MST, địa chỉ, ngành nghề (theo mặt hàng bán ra), giám đốc, kỳ; kính gửi "Thuế cơ sở 3 Thành phố Đồng Nai". Khối có trường trộn Ten_NNT, MST, Dia_chi, Giam_doc: nếu không trộn thì kiểm tay.
8. **Gộp vào `TONG HOP.docx` (mặc định, không hỏi lại).** Sau khi dựng xong bộ xác minh (kể cả cam kết), CHUYỂN toàn bộ nội dung vào CUỐI `TONG HOP.docx` của vụ, rồi bỏ file `Ho so xac minh.docx` riêng. Cách làm (python-docx):
   - Sao lưu cả hai file ra thư mục tạm (`%TEMP%`), KHÔNG để file sao lưu trong `0. BIEN BAN`.
   - Đưa `sectPr` cuối của TONG HOP vào `pPr` của đoạn cuối cùng (ngắt section sang trang mới), thêm lần lượt mọi phần tử body của file xác minh (deepcopy), trừ `sectPr` cuối.
   - Gỡ `footerReference`/`headerReference` (TONG HOP không có header/footer, tránh tham chiếu rId hỏng), rồi gán `sectPr` cuối của file xác minh làm `sectPr` cuối TONG HOP.
   - Kiểm: mở bản sao đã bỏ `<w:mailMerge>` trong settings.xml bằng Word COM, lấy `ComputeStatistics(2)`; không `ExportAsFixedFormat` trên bản có Mail Merge (treo).
9. **Dọn sao lưu.** Sau khi gộp xong, chuyển mọi file `*backup*`, `*.bak*` trong `0. BIEN BAN` ra thư mục tạm, chỉ để lại file chính (Bang tinh.xlsx, TONG HOP.docx, QĐ, PDF đã ký). Làm luôn, không hỏi lại.
10. **Kiểm tra** (xem mục Kiểm chứng).

## 3 bước đánh giá NCC (dùng kết quả skill tổng hợp HĐĐT - Bảng kê)
Nguồn duy nhất: `Tong_hop_HDDT_BangKe_<MST>_<KY>.xlsx` (skill `tong-hop-hddt-bang-ke-4-sheet`). Chốt từ vụ Thành Sen 07/12/2026.

**Bước 1 - Danh sách và trạng thái.** Đọc sheet `Tong_hop_trang_thai_rui_ro` (Phần I theo trạng thái ĐKKD, Phần III NCC bất thường) và cột `Tình trạng hoạt động` của `Bang_ke_Mua_vao` / `HDDT_Mua_vao`. Áp quy tắc lọc ở Quy trình bước 1. Chi nhánh (MST có hậu tố `-xxx`) lấy trạng thái công ty mẹ 10 số.

**Bước 2 - Số tiền.** Cộng theo `MST_chuan` trên sheet `Bang_ke_Mua_vao` (bảng kê công ty cung cấp). HĐĐT chỉ để đối chiếu. Không lấy số KQ2.1/KQ3. NCC có giá trị mua vào chưa thuế trên bảng kê = 0 (kể cả chỉ có trên HĐĐT mà bảng kê không kê khai, như Tân Việt Nhật chi nhánh -003 vụ Thành Sen) thì **bỏ khỏi danh sách xác minh** ở cả BBLV, Công văn và Tờ trình, đồng thời ghi chú báo user. Lệch bảng kê và HĐĐT thì ghi chú, không tự chọn số khác bảng kê.

**Bước 3 - Đối chiếu nhóm bị loại và tổng.**
- Mọi NCC bị loại phải ghi lý do đúng trạng thái: "đang hoạt động" hoặc "ngừng đã hoàn thành thủ tục". KHÔNG ghi "không có trong danh bạ" (đã sai ở vụ Thành Sen: 8 NCC thực ra đang hoạt động).
- NCC không MST, hoặc MST (cả MST gốc) không có trong `Danh ba NNT.xls`: báo user quyết, không tự đưa vào hay loại.
- Kiểm: số dòng bảng NCC trên Biên bản làm việc = Công văn xác minh = Tờ trình xác minh = số NCC giữ (có tiền bảng kê > 0); tổng tiền biên bản = tổng bảng kê của các NCC đó. Cột trạng thái của file tổng hợp tin cậy hơn danh bạ cục bộ (danh bạ trong thư mục vụ chỉ có vài trăm MST).
- Đã ghi cờ F0/Công an ở cột `Cảnh báo rủi ro` thì nêu trong tờ trình NCC.

## Khi nào chạy
- Mặc định chạy ngay sau khi lập hồ sơ về (biên bản, quyết định xử phạt) của vụ, user không cần nhắc. Chỉ bỏ qua khi user nói không lập.
- Phân công và kiểm soát: trợ lý `ho-so-xac-minh` làm theo phân công của trưởng phòng; `quan-ly-ho-so-kiem-tra` thẩm định cuối dây chuyền (workflow `day-chuyen-ho-so-kiem-tra`, bước 4).

## Thể thức đã chốt
- Người ký: Nguyễn Thị Lệ An (hỏi lại nếu vụ khác người ký).
- Ký hiệu: `Số:         /TCS3-KTr1`; đoạn Số canh dưới chữ "CƠ" của tiêu đề (indent trái 795 twips trong ô, đã kiểm bằng PDF).
- Tên tổ: "TỔ KIỂM TRA SỐ 1".
- Ngày ban hành công văn xác minh: bỏ trống năm ("năm       "), để người ký điền.
- Màu chữ đen toàn bộ.
- 2 tờ trình có 2 dòng ý kiến lãnh đạo: "Nhất trí với ý kiến đề xuất... ☐" (ô check Wingdings `F0A8`, tạo bằng `w:sym w:font="Wingdings" w:char="F0A8"`) và "Ý kiến khác: ....".
- Căn cứ viện dẫn: CV 1873/TCT-TTKT (01/06/2022); QĐ 1161/QĐ-CT (14/08/2026 của Cục trưởng Cục Thuế, quy trình kiểm tra thuế). QĐ 970/QĐ-TCT đã bị thay thế, KHÔNG dùng (user chốt 07/12/2026). Câu mẫu: "Quy trình kiểm tra thuế ban hành kèm theo Quyết định số 1161/QĐ-CT ngày 14/08/2026 của Cục trưởng Cục Thuế;".

## Bẫy
- Word mở file: không sửa được, nhờ user đóng rồi mới sửa. Luôn backup `.bak-truoc-...` cạnh file trước khi sửa.
- Sửa docx bằng python-docx/lxml; chạy `python -I` thì bỏ qua PYTHONIOENCODING, đặt `sys.stdout.reconfigure(encoding='utf-8')` trong script.
- Word COM `Information(5)` sai vị trí sau khi đổi indent: đo vị trí chữ bằng PDF xuất ra rồi PyMuPDF.
- Cột "Tình trạng" chữ dài làm công văn NCC tăng trang: chỉnh độ rộng cột (vụ mẫu `450,1150,2750,1850,2869` twips) và kiểm chữ ký không rớt lẻ trang.
- Số NCC có thể lệch giữa các nguồn (vụ mẫu: Toàn Việt 4.618.716.499 so với 3.754.898.653; Thành Sen: Sông Bé KQ3 3.789.871 so với bảng kê 4.244.416). Mặc định dùng số bảng kê (bước 2), nêu chênh lệch cho user.
- Công văn gửi đi chưa kèm bảng kê hóa đơn từng NCC; nhắc user nếu cần đính kèm.

## Kiểm chứng
- Xuất PDF bằng Word COM (`ExportAsFixedFormat`), đếm trang (vụ mẫu 14 trang: biên bản 3, CV NCC 3, tờ trình NCC 2, CV TNCN 4, tờ trình TNCN 1, công văn cam kết 1).
- Tổng tiền bảng NCC trong biên bản khớp nguồn; số dòng bảng NCC và TNCN khớp danh sách lọc.
- Tìm lại các dấu hiệu: cột số tiền còn sót trong công văn NCC, năm 2026 còn trong ngày ban hành, thiếu ô check, chữ không đen.
- Báo user rõ những gì chưa kiểm được (bản in thật).
- [2026-12-15] Vụ Thanh Thanh Phương: user chốt công văn cam kết doanh thu, chi phí đặt TRƯỚC Biên bản làm việc trong hồ sơ xác minh (trước đây ở cuối). Kiểm bằng Word COM: cam kết trang 42, biên bản làm việc trang 43, tổng 48 trang.
