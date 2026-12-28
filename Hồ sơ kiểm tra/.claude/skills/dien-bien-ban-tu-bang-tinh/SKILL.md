---
name: Điền biên bản từ Bảng tính
description: Điền BBXN/BBKT từ DTCHEP (Tầng 2 mô hình Hybrid), kiểm tra số gõ cứng, đối chiếu sổ khi lệch TINH PHAT, đồng bộ QĐ/thu hồi hoàn, dọn bak.
group: Tài chính
updated: '2026-12-26'
learned_updated: '2026-12-26'
---
# Điền biên bản từ Bảng tính

Hoàn thiện `TONG HOP.docx` sau khi đã có số trên Bảng tính: điền Biên bản xác nhận (BBXN) và Biên bản kiểm tra (BBKT) từ sheet `DTCHEP`/`DCHEP`, đối chiếu sổ khi lệch sheet tính phạt, đồng bộ file QĐ riêng với khối trong TONG HOP, chèn ngày công bố / kiểm tra / báo cáo, rồi dọn file bak/backup thừa trong thư mục vụ.

Skill đứng **sau** `nhap-bang-tinh-tu-bao-cao-hdkd` / `boc-tach-bang-tinh-phan-tich` và **trước hoặc song song** bước chuẩn hóa/xuất của `ho-so-kiem-tra-ke-hoach`. Không dựng Word từ trang trắng; chỉ điền trên phôi / `TONG HOP` đang có.

## Khi nào dùng

- "điền biên bản từ Bảng tính", "đổ DTCHEP vào BBXN/BBKT", "cập nhật biên bản xác nhận / biên bản kiểm tra".
- "kiểm tra số gõ cứng trên DTCHEP", "cảnh báo mềm số liệu không công thức", "hardcoded check DTCHEP".
- "cập nhật TONG HOP theo Bảng tính và sổ", "hỏi chỗ lệch trước khi sửa".
- "đồng bộ QĐ riêng với TONG HOP", "xuất lại QĐ sau khi canh tay".
- "chèn ngày công bố / ngày báo cáo vào hồ sơ".
- "dọn bak", "xóa backup Excel/Word trong thư mục BIEN BAN".

## Chuẩn bị

- Thư mục vụ `...\0. BIEN BAN\` có `TONG HOP.docx`, `Bang tinh*.xlsx` (ưu tiên bản khớp thời kỳ), và (nếu đã xuất) `QD Kiem tra....docx`, `QDgiam sat....docx`, QĐ XPHC / QĐ thu hồi hoàn.
- Chuẩn mắt: `templates/TONG HOP CHUAN DINH DANG.docx` (bản tay VPT).
- Phân công đoàn + nội dung kiểm tra trên sổ JAVIS PRO (TD: QLDN + bán hàng; TV: tài chính - hoặc theo vụ đang làm).
- Ngày vụ: công bố, bắt đầu, kết thúc, ký BBKT, báo cáo (từ sổ hoặc user chốt).
- Ba nguồn số: sheet `DTCHEP`, sheet `TINH PHAT + CHAM NOP (C T)`, sổ `Danh sach kiem tra quyet toan pro.xlsm`. Lệch tổng truy thu / chậm nộp / phạt / thu hồi hoàn thì hỏi user trước khi ghi.
- Backup `.bak-*` trước khi sửa XML/run lớn; sau khi xong mới dọn (bước 5).

Chi tiết cấu trúc từng năm BBXN/BBKT: `references/cau-truc-bbxn-bbkt.md`.

## Quy trình

### 1. Điền BBXN và BBKT từ Bảng tính (Tầng 2 Mô hình Hybrid)

> **Vai trò Tầng 2:** Word Mail Merge (Tầng 1) chỉ trộn được các trường thông tin chung và tổng tiền 1-1 từ sheet `01_DA_BAN_HANH`. Các bảng ma trận số liệu chi tiết phân bổ nhiều năm từ `Bang tinh.xlsx` (BBXN Trưởng đoàn 2 dòng, BBXN Thành viên, BBKT và Mục III NSNN) bắt buộc phải do Tầng 2 này điền trực tiếp từ `DTCHEP`, `LOẠI LƯƠNG`, `TINH PHAT + CHAM NOP`. Bắt buộc quét và xóa sạch 100% số liệu mẫu cũ của phôi (các con số 13,7 tỷ, 78,4 triệu...).

1. Đối chiếu `TONG HOP` đang in với `DTCHEP` và sổ. Sheet `TINH PHAT` cộng trùng chậm nộp GTGT (dòng sắc thuế đã gom rồi dòng thu hồi hoàn cộng lại) thì lấy tổng trên sổ. Chỗ lệch khác: hỏi user, rồi mới ghi.
2. Đọc sheet **`DTCHEP`** (còn gọi `DCHEP`) bằng `openpyxl` `data_only=True`: số báo cáo / số kiểm tra / chênh lệch theo năm và theo chỉ tiêu chi phí.
3. **Quét số gõ cứng (cảnh báo mềm, KHÔNG chặn):** mở thêm workbook `data_only=False`, với mỗi ô chênh lệch lớn của từng năm kiểm tra xem ô có công thức (bắt đầu `=`) hay có sheet bảng kê chi tiết đi kèm không. Ô là số nhập tay và không có sheet chi tiết thì ghi lại (ô, năm, chỉ tiêu, số tiền) để báo cuối lượt. **Vẫn đổ số bình thường** vào BBXN/BBKT/QĐ XPHC/TONG HOP; không sửa số, không bỏ năm đó.
4. Khớp chỉ tiêu với phân công đoàn. **Ưu tiên đọc cột AA (Trưởng đoàn) và AB (Thành viên) trên sổ; ai được phân công 2 nội dung thì tách 2 dòng (TT 1, 2) trong bảng năm; các mặc định bên dưới chỉ dùng khi sổ trống:**
   - Thành viên (BBXN TV): mặc định Chi phí tài chính (1 chỉ tiêu/năm).
   - **BBXN chỉ đưa chỉ tiêu chi phí được phân công vào bảng (chốt 2026-12-04 & cập nhật 2026-12-06):** không đưa dòng chỉ tiêu thuế GTGT vào bảng số liệu, không ghi "Thuế GTGT đầu vào được khấu trừ" ở Mục I. **Riêng phần lời giải trình**: khi khoản điều chỉnh giảm chi phí do loại hóa đơn có thuế GTGT đầu vào khấu trừ tương ứng, bổ sung câu giải trình thuế GTGT đầu vào ngay dưới câu loại chi phí hóa đơn theo mốc `01/07/2025` (xem mục "Bổ sung 2026-12-06" bên dưới).
   - Trưởng đoàn (BBXN TD): mặc định Chi phí QLDN và Chi phí bán hàng - **2 chỉ tiêu/năm trong cùng một bảng**, đánh **TT = 1** cho QLDN và **TT = 2** cho bán hàng (không tách hai bảng riêng theo chỉ tiêu). Vụ có thêm giá vốn hàng bán thì giữ đúng số chỉ tiêu đã có trên phôi/TONG HOP.
   - Tên chỉ tiêu trong cột CHỈ TIÊU (và trong mục I/II nói chung) **không gạch đầu dòng `-`**, chỉ ghi thẳng tên nội dung và thống nhất là **`Chi phí quản lý doanh nghiệp`** (không dùng tên cũ `Chi phí quản lý kinh doanh`).
5. Với **mỗi năm** trong thời kỳ kiểm tra, trên BBXN giữ đúng khối phôi:
   - Dòng năm **đậm không nghiêng** + tab + `Đơn vị tính: Đồng` nghiêng cùng dòng (tab right ~8931); không tách ĐVT ra dòng riêng.
   - Bảng phôi: `TT | CHỈ TIÊU | SỐ BÁO CÁO | SỐ KIỂM TRA | CHÊNH LỆCH` (TT là số thứ tự chỉ tiêu trong năm đó, 1/2 như trên - không phải số thứ tự năm).
   - Có chênh: thêm dòng tiêu đề **`Giải trình số liệu chênh lệch qua kiểm tra:`**, xuống hàng mới bắt đầu bằng `*/` rồi nội dung giải trình + căn cứ pháp lý theo năm (xem dưới).
   - Không chênh: chỉ một dòng `*/ Không chênh lệch.` viết thường - không có dòng tiêu đề "Giải trình..." phía trên, không giữ khung giải trình của năm có chênh.
6. **BBXN không ghi** TNTT tăng / thuế TNDN truy thu (phần đó thuộc BBKT).
7. Trên **BBKT**, làm theo mục "Bố cục BBKT (chốt 2026-12-04)" bên dưới. Năm không chênh: chỉ `*/ Không chênh lệch.` Năm có miễn giảm TNDN (ND398): chèn **2 dòng** vào bảng năm đó (miễn giảm; thuế TNDN còn phải nộp); dòng truy thu lấy số **sau miễn giảm**; tổng nhiều năm lấy ô sổ khi cộng tay lệch 1 đồng.
8. Câu loại **chi phí tài chính** thống nhất: `Công ty hạch toán chi phí lãi vay không tương ứng doanh thu` (không dùng cụm cũ "không đúng quy định", không EBITDA). Ngoại lệ: số dư lẻ TK 6358 / cộng sai số học (vd 171 đồng) ghi `do Công ty cộng sai số học`, thống nhất BBXN TV và BBKT.
9. Căn cứ pháp lý theo năm:
   - Trước 2025 (vd 2021-2022): `Điều 4 Thông tư 96/2015/TT-BTC ngày 22/06/2015`.
   - Từ 2025: `Điều 10 Nghị định số 320/2025/NĐ-CP` (+ Thông tư hướng dẫn nếu có trong hồ sơ).
10. Giá trị bằng **0** ghi số `0` (hoặc `0 đồng`), không thay bằng gạch ngang `-`.
11. Giữ 100% layout phôi (tab, bảng, floating Mẫu số). Chỉ điền số và lời nghiệp vụ; không normalize hàng loạt giãn dòng/font toàn file.
12. Cuối lượt, nếu bước 3 có ô bị đánh dấu, thêm vào báo cáo cho user (và ghi 1 dòng vào `wiki/_open-questions.md`) dạng:
   > `[LƯU Ý NGHIỆP VỤ]: Ô DTCHEP!E372 (giá vốn 2026: -826.764.409 đồng) là số gõ cứng, không có công thức. Hồ sơ đã được hoàn tất và điền số bình thường; đoàn kiểm tra lưu ý chuẩn bị chứng từ chứng minh khi làm việc.`

### 2. Đồng bộ QĐ riêng sau canh tay

1. Sau khi user (hoặc lượt trước) đã canh `TONG HOP.docx`, **không** lấy bak-r cũ làm chuẩn mắt.
2. Sao khối **Quyết định kiểm tra** và **Quyết định giám sát** trong TONG HOP ra file riêng:
   - `QD Kiem tra tai cty <Ten>.docx`
   - `QDgiam sat tai cty <Ten>.docx`
3. Khớp nội dung + format với khối tương ứng trong TONG HOP (Điều, thụt 1 cm, gạch VML QĐKT canh giữa, QĐGS căn cứ nghiêng, Điều 4 đậm). Mỗi file QĐ gọn **1 trang A4**.
4. Ngày tháng trên header QĐ khi dự thảo để trống toàn bộ ngày, tháng và năm dạng `Trấn Biên, ngày       tháng       năm      ` (không giữ năm 2026 cố định). Ký hiệu để khoảng trống dài `Số:              /QĐ-TCS3` (tuyệt đối không dùng mã tạm `DU_THAO-TRINH-KY`). Khi QĐKT/QĐGS đã có số và ngày ban hành chính thức thì giữ nguyên, không cập nhật hay ghi đè lại số/ngày ở các lần xử lý sau.
5. QĐ XPHC và QĐ thu hồi hoàn: cập nhật tiền theo sổ (truy thu, thu hồi hoàn, chậm nộp, phạt). QĐ thu hồi hoàn điền số tài khoản và tên ngân hàng của DN nếu hồ sơ/sổ đã có; thiếu thì để trống và hỏi.
6. Có thể dùng `scripts/xuat_ho_so_tron_goi.py` hoặc script đồng bộ QĐ của vụ; sau khi chạy phải **đối chiếu lại** với TONG HOP vừa canh tay (tránh lệch giờ file như vụ VPT).

### 3. Chèn ngày công bố / kiểm tra / báo cáo

Lấy mốc từ sổ JAVIS PRO hoặc từ user, rồi điền đúng chỗ trong TONG HOP (và file liên quan nếu đã tách):

| Mốc | Điền vào |
| :--- | :--- |
| Ngày công bố (`Ngay_cong_bo`) | BBCB (Mẫu 08/KTT), Giấy giao QĐ, Biên bản phân công, đoạn mở BBKT |
| Ngày kết thúc (`Ngay_ket_thuc`) | BBXN Thành viên (15h00), BBXN Trưởng đoàn (16h00), **Biên bản công khai và bàn giao dự thảo BBKT (Mẫu 15/KTT, 16h30)**, chỗ kết thúc kiểm tra |
| Ngày ký BBKT (`Ngay_ky_BBKT`) | BBKT chính thức (Mẫu 14/KTT), mốc tính chậm nộp, dòng kèm theo của Phụ lục hóa đơn |
| Ngày báo cáo (`Ngay_bao_cao`) | Báo cáo kết quả kiểm tra, Báo cáo nội dung giám sát, Biên bản làm việc giám sát (Mẫu 04-TTKT; tiêu đề tách dùng `Ngay_bao_cao_dd/_MM/_yyyy`, thân bài dùng `Ngay_bao_cao` không gắn switch `\@`) |

Không tự bịa ngày. Thiếu mốc thì hỏi hoặc ghi chỗ trống theo phôi. Sau khi chèn, rà lại checkbox BCGS:
- **Chuẩn ô hiện tại (từ 2026-10-27, phôi `MAUTONG HOP.docx` đã cập nhật sẵn): ☐ (trống) / ☑ (đã chọn)**, ký tự Unicode đặt **ngay sau nhãn chữ** đúng vị trí phôi gốc. Không dùng lại Wingdings (`¨`/`þ`), không đặt ô ở đầu chữ.
- **Giữ nguyên trạng thái đã tích** của bản cũ khi sửa/chèn thêm nội dung; mục 5 thường tích "Không có phản ánh", để trống "Không vi phạm" / "Có vi phạm" trừ khi user chốt khác.
- Mục 9 có **3 lựa chọn** cùng hàng: "Có thực hiện kiểm tra", "Không thực hiện kiểm tra", "Không có thông tin thu thập từ bên ngoài" - cả 3 đều phải có ô riêng (phôi cũ từng thiếu ô ở lựa chọn thứ 3, đã vá).

### 4. Rà thể thức sau khi điền số (BẮT BUỘC, kể cả vụ giải thể)

Điền số xong **chưa phải là xong**: vụ lập từ phôi khác (GT giải thể, hoàn thuế) thường chưa có các chuẩn của `ho-so-kiem-tra-ke-hoach`. Rà đúng 4 việc này trên TONG HOP + từng file QĐ/tờ trình riêng:

1. **Khoảng ký 5 dòng**: giữa dòng chức danh cuối và dòng tên phải cách nhau mặc định đúng 5 dòng (5 đoạn trống) trong cùng 1 ô (tờ trình, báo cáo kết quả, phân công, đề nghị ý kiến pháp lý, bàn giao, tờ trình hoàn, quyết định). Quét bằng script: đi từ dòng tên ngược lên, đếm đoạn trống liền trước.
2. **Chống rớt trang**: sau khi tăng dòng phải kiểm tra hiển thị. Nếu rớt sang trang mới thì tự động giảm xuống **4 dòng** (chuẩn NĐ 30/2020) để gói gọn trong trang in.
3. **Quyết định**: `Số` thẳng dưới chữ `sở`; ký hiệu để khoảng trống dài `Số:              /QĐ-TCS3` (cấm dùng mã tạm); `Trấn Biên, ngày       tháng       năm      ` (bỏ trống toàn bộ ngày, tháng và năm, không giữ năm 2026 cố định, canh giữa ô); các `Điều 1, 2, 3...` đậm. Căn cứ QĐ 1377/QĐ-CT chốt thống nhất năm 2025 (ngày 30/06/2025). Sau khi đã ban hành: không ghi đè lại số/ngày.
4. **Đếm lại trang thật** rồi điền đoạn kết từng biên bản (số trang đổi mỗi khi thêm/bớt dòng ký).
5. **Đặc thù hồ sơ kiểm tra giải thể trên nền kế hoạch (vụ giải thể)**:
   - **Mục III Nghĩa vụ NSNN**: Bắt buộc phải điền đủ số liệu các năm trong thời kỳ kiểm tra (số phát sinh phải nộp suy ra từ kết luận 1.2 và 1.5: `(3)=0`, `(6)=(4)`, `(7)=(3)+(4)+(5)-(6)`), không được để trống hay dùng gạch ngang như phôi kế hoạch thông thường.
   - Bổ sung văn bản đóng mã số thuế / từ chối nhận lại số tiền nộp thừa (điền MST từng ô) và rà soát thủ tục hoàn/bù trừ giải thể theo quy định (Điều 32 NĐ 181/2025/NĐ-CP).

### 5. Dọn bak / backup

Chỉ chạy khi user bảo dọn hoặc sau khi đã chốt file live và có bằng chứng lưu thành công:

- Xóa trong thư mục `0. BIEN BAN\`: `*.bak*`, `TONG HOP.bak-*`, `*_backup*.xlsx`, file `.md` tạm không thuộc hồ sơ.
- **Giữ** file live: `TONG HOP.docx`, QĐ riêng, PDF đã ký (nếu có), `Bang tinh*.xlsx` đang dùng, `hoso.zip` mới nhất.
- Liệt kê lại thư mục bằng tool sau khi xóa; chỉ xác nhận đã xóa khi lệnh trả thành công.

### 6. Chỉ lưu trên D (chốt 2026-12-26)

Hồ sơ chỉ đọc và ghi trên `D:\01. Cong tac kiem tra`; không chép sang Drive G, trừ khi user yêu cầu rõ trong lượt đó.

## Bổ sung 2026-11-25 (vụ T&T Biên Hòa)

- **Đối chiếu DTCHEP trước khi viết giải trình**: đọc cột chênh lệch (E) và số kiểm tra (D) của từng chỉ tiêu, không chỉ lấy số kê khai ở KQKDSXKD. Chỉ tiêu bị loại 100% (vd CPTC 2025: D=0, E=-C) thì bảng ghi báo cáo X, kiểm tra 0, chênh lệch -X và có `*/` giải trình theo mẫu; tuyệt đối không ghi `Không chênh lệch`.
- Nguyên nhân loại do user chốt (vd `hạch toán chi phí tài chính không phục vụ hoạt động sản xuất, kinh doanh của công ty`) ghi nguyên văn sau `do`, rồi `Căn cứ ...` theo năm. Hỏi nếu chưa có.
- Chi phí quản lý = bán hàng + QLDN gộp một dòng khi user dặn không đưa chi phí bán hàng; tên chỉ tiêu theo chốt riêng của vụ.
- Năm không chênh lệch của mọi chỉ tiêu: chỉ `*/ Không chênh lệch.`, xóa sạch giải trình mẫu cũ và bảng thừa của vụ khác.
- Mục III NSNN: lấy từ sheet QHNS (vd `QHNS 970`) đủ 5 cột, kiểm lại công thức cột (7) = (3)+(4)+(5)-(6).
- Ngày chèn theo bảng ánh xạ trong `ho-so-kiem-tra-ke-hoach` (công bố, kết thúc, báo cáo, QĐKT); điền số QĐKT/QĐGS đã có trên sổ.
- Khi thay chữ: giữ `rPr` và `xml:space="preserve"` của run gốc; không ghi lại cả đoạn.
- Lệch 1 đồng giữa Bảng tính và sổ: nguyên nhân là làm tròn. Sửa ở Bảng tính (xem `cap-nhat-so-tu-tinh-phat-cham-nop`), không sửa số trong biên bản.

## Bổ sung 2026-12-04 (vụ Phát Hoàng Long) - áp dụng mặc định, không chờ user nhắc

### BBXN trưởng đoàn: khoản điều chỉnh lương
- Năm có loại chi phí lương: chèn ngay sau câu nguyên nhân một bảng 4 cột `STT | MST/CCCD | Họ và tên | Số tiền` + dòng `Cộng` (khớp số loại trên sheet `LOẠI LƯƠNG`). Câu dẫn ghi số người dạng `(09 cá nhân)`, không ghi "chi tiết tại Phụ lục 02".
- **Không lập Phụ lục 02** danh sách lương riêng (trùng bảng). Phụ lục hóa đơn giữ, đánh số theo năm (xem mục Phụ lục).
- User dặn **không thêm chi tiết bảng lương vào biên bản**: không chèn bảng 4 cột năm còn thiếu; giữ bảng/caption năm đã có. Không tự xóa bảng 2022/2023 nếu user chỉ nói "không thêm".
- MST/CCCD lấy **theo dữ liệu của chính năm đó**; một người có 2 số CCCD ở 2 năm thì giữ đúng số từng năm, không hợp nhất.
- Năm có nhiều khoản: câu dẫn `*/ Chi phí quản lý doanh nghiệp giảm X đồng, gồm:` rồi từng khoản xuống hàng, đầu dòng `+` (lương/KH một dòng; phần còn lại một dòng kèm `Chi tiết phụ lục đính kèm`), mỗi khoản có căn cứ riêng theo năm.
- Bảng làm BBXN dài thêm: đếm lại trang bằng Word, sửa đoạn kết "bao gồm 0N trang".

### Bố cục BBKT (thay khối giải trình cũ của phôi)
1. **Bảng số liệu mỗi năm** chỉ giữ: Chi phí bán hàng, Chi phí quản lý doanh nghiệp (đúng các chỉ tiêu phân công), Thu nhập chịu thuế, Chuyển lỗ, Thuế suất, Thuế TNDN (năm có LN kế toán trước thuế điều chỉnh thì thêm dòng đó). **Bỏ** khối GTGT, dòng Doanh thu, Giá vốn, Thu nhập tính thuế, dòng tiêu đề `THUẾ TNDN`; đánh lại TT.
2. **Giải trình mỗi năm chênh:** `Công ty báo cáo thu nhập chịu thuế A đồng, Đoàn kiểm tra xác định thu nhập chịu thuế B đồng, tăng/giảm C đồng, nguyên nhân:` -> xuống hàng -> **chép nguyên văn** giải trình của BBXN trưởng đoàn (và thành viên nếu có, bao gồm câu giải trình thuế GTGT đầu vào tương ứng của hóa đơn bị loại theo mốc `01/07/2025` nếu có), dẫn chiếu đúng số Phụ lục (`chi tiết tại Phụ lục 01` / `Phụ lục 02`). Dùng cụm **"thu nhập chịu thuế"**, không dùng "thu nhập tính thuế".
3. **Không đưa bảng danh sách lương** vào BBKT (chỉ nằm ở BBXN), bỏ cả chữ "Cụ thể:".
4. **Truy thu:** mỗi sắc thuế một dòng riêng, **TNDN trước, GTGT sau**; năm giảm lỗ thêm dòng `Giảm lỗ: ... đồng.`
5. **Cỡ chữ 13** cho toàn bộ nội dung BBKT từ sau tiêu đề đến bảng chữ ký, kể cả bảng số liệu.
6. **Kết luận:** giữ nguyên câu chữ của phôi, chỉ cập nhật số tiền (bằng trường Mail Merge, không gắn switch `\#`). Không thêm câu đánh giá của Javis, không thêm dòng "Tổng cộng" hay phần chậm nộp nếu phôi không có.
7. Đoạn kết: điền số trang thật (`gồm 05 trang`), không để `......`; Phụ lục nằm trang riêng không tính vào số trang biên bản.
8. **Mục III NSNN (vụ kế hoạch - chốt 2026-12-06):** chỉ lấy đúng các sắc thuế/dòng có trên sheet `QHNS` (vd `QHNS 970` chỉ có TNDN thì bảng Mục III trên Word chỉ để TNDN, **tuyệt đối không tự chèn thêm dòng GTGT vào Mục III trên Word** khi sheet `QHNS` không có và user không yêu cầu). QĐ XPHC và dòng truy thu / kết luận BBKT vẫn giữ trường trộn GTGT theo sổ.

### Căn cứ pháp lý năm 2025 trở đi (ghi đủ ngày)
`Căn cứ Điều 10 Nghị định số 320/2025/NĐ-CP ngày 15/12/2025 và Thông tư số 20/2026/TT-BTC ngày 12/03/2026` - dùng cho **mọi khoản** năm 2025 (hóa đơn lẫn lương), trên cả BBXN và BBKT. Bản nháp của trưởng đoàn còn dẫn Điều 4 TT 96/2015 cho năm 2025 thì sửa và báo user.

### Khi user cập nhật số trên sổ (Mail Merge)
- Các số tổng và số bằng chữ (`Tong_*`, `Phat_*`, `*_chu`) là trường trộn: user sửa sổ thì **Javis không sửa lại TONG HOP**. Chỉ đối chiếu trường trộn với dòng sổ, quét số cũ ngoài trường trộn, và báo các chỗ gõ cứng nếu có.
- Nhắc user: đóng sổ, mở Word, bấm Yes ở hộp SQL, Preview Results; trước đó file vẫn hiện số cũ.
- Đối chiếu thêm với sheet `TINH PHAT + CHAM NOP`: phạt 20% chỉ tính trên một phần truy thu (vd chỉ năm 2025) thì câu "theo tỷ lệ 20% trên số thuế truy thu" trong QĐ XPHC dễ không khớp; báo user.

### Cảnh báo phân công và Bảng tính (bắt buộc)

Trước khi đổ BBXN trưởng đoàn, so sổ (cột AA) với KQKDSXKD/DTCHEP. Bảng tính có 2 dòng chi phí quản lý doanh nghiệp và chi phí bán hàng (bán hàng khác 0) nhưng phân công ghi `Chi phí quản lý kinh doanh` thì báo user: `[CẢNH BÁO PHÂN CÔNG]: QLDN = X, bán hàng = Y, phân công ghi chi phí quản lý kinh doanh. Gộp một dòng (X+Y) hay tách hai dòng?` Chưa có trả lời thì tạm gộp X+Y một dòng và ghi rõ trong báo cáo. Công thức DTCHEP phải cộng cả bán hàng khi gộp.

## Bổ sung 2026-12-06 (vụ Thành Sen) - áp dụng mặc định

1. **Giải trình thuế GTGT đầu vào tương ứng khi loại hóa đơn chi phí** (áp dụng trên cả BBXN và BBKT ngay dưới câu loại chi phí hóa đơn):
   - Hóa đơn phát sinh **trước 01/07/2025**: `"Thuế GTGT đầu vào được khấu trừ giảm tương ứng là <số tiền> đồng, do Công ty hạch toán các khoản chi không có đủ hóa đơn, chứng từ theo quy định. Căn cứ theo khoản 10 Điều 1 Thông tư 26/2015/TT-BTC ngày 27/02/2015 của Bộ Tài chính."`
   - Hóa đơn phát sinh **từ/sau 01/07/2025**: `"Thuế GTGT đầu vào được khấu trừ giảm tương ứng là <số tiền> đồng, do Công ty hạch toán các khoản chi không có đủ hóa đơn, chứng từ theo quy định. Căn cứ theo Điều 26 Nghị định 181/2025/NĐ-CP"` (ghi theo đúng căn cứ hiện hành).
2. **Câu lý do loại chi phí tiền lương**: mặc định dùng `"do Công ty hạch toán chi phí lương không đúng quy định"` (kèm căn cứ theo năm) thống nhất ở cả BBXN trưởng đoàn và BBKT, trừ khi user chỉ định lý do khác.
3. **Phụ lục hóa đơn kèm Biên bản kiểm tra**:
   - **Đủ 8 cột (bắt buộc có cột Mặt hàng)**: `STT | Số HĐ | Ngày HĐ | Tên người bán | MST | Mặt hàng | Giá trị chưa thuế | Thuế GTGT`.
   - **Ngày hóa đơn**: lấy nguyên văn ngày trên bảng kê công ty gửi, tuyệt đối **không cộng thêm 7 giờ (UTC)** làm lệch ngày. Hóa đơn kê khai sai kỳ: giữ ngày trên HĐ, xếp dòng vào phụ lục **năm loại** (vd HĐ 0013467 ngày 10/01/2021 loại năm 2022).
   - **Tách phụ lục theo năm** khi user yêu cầu (mặc định vụ có HĐ loại nhiều năm, chỉ QLDN): **Phụ lục 01 = năm đầu có HĐ**, **Phụ lục 02 = năm sau**; tiêu đề `Phụ lục 0N - Bảng kê hóa đơn và thuế GTGT năm 20xx`. Câu giải trình năm đó ghi `Chi tiết Phụ lục 0N đính kèm`. Năm GTGT = 0 / không có HĐ phụ lục thì giữ `Chi tiết phụ lục đính kèm`, không bịa dòng GTGT 0.
   - **Gộp một bảng (chốt 15/12/2026, vụ Thanh Thanh Phương, thay cho tách PL01/PL02 theo năm):** tiêu đề `BẢNG KÊ HÓA ĐƠN KHÔNG HỢP LỆ`, dòng phụ `Chi phí quản lý doanh nghiệp, kèm thuế GTGT đầu vào tương ứng`. Bảng 8 cột, chỉ giữ dòng CÓ hóa đơn và tên người bán (bỏ lãi vay, phí ngân hàng, điện thoại, điện, sửa xe và khoản không có người bán). Có dòng `Năm 20xx`, `Cộng năm 20xx` và `Tổng cộng`. Cuối bảng kê chèn khối chữ ký chép từ BBKT (Giám đốc, Kế toán, Thành viên, Trưởng đoàn).
   - **Phụ lục chỉ đính BBXN**, BBKT không đính và không có câu `Chi tiết phụ lục đính kèm`. Câu dẫn trong BBXN: `Chi tiết Bảng kê hóa đơn không hợp lệ đính kèm`. Tổng bảng kê có thể thấp hơn số giải trình vì khoản không hóa đơn bị bỏ; báo user phần chênh.
   - **Tách theo chuyên đề** chỉ khi cả bán hàng và QLDN cùng có hóa đơn loại riêng. Dòng `(Kèm theo Biên bản kiểm tra ngày ... tại ...)` khớp `Ngay_ky_BBKT` và `Ten_NNT`. Đặt phụ lục sau đoạn kết BBKT, ngắt trang, không tính vào số trang biên bản.
   - Điền số xong: gỡ chữ `MERGEFIELD <tên trường>` còn dính sau số đã điền, và số trùng dạng `đồng;618.740.991` / `2132580,0`. Đếm trang BBKT bằng Word COM trên **bản copy local** (không mở file ổ G:).
4. **Định dạng số tiền và ngày tháng trong Tầng 2 & Mail Merge**:
   - Mọi số tiền ghi vào bảng và cache hiển thị của trường trộn phải định dạng `#.##0` (dấu chấm hàng nghìn, vd `3.711.345`), quét gỡ sạch mọi switch `\# "#,##0"` còn sót.
   - Mọi trường ngày đầy đủ không gắn switch `\@ "dd/MM/yyyy"` (tránh đảo ngày `11/12/2026` thành `12/11/2026` trên Biên bản làm việc giám sát trang 32); 4 tiêu đề ngày tách (Báo cáo kết quả, Kế hoạch giám sát, Báo cáo nội dung giám sát, Biên bản làm việc giám sát) dùng trường cột phụ `Ngay_bao_cao_dd/_MM/_yyyy` và `Ngay_QDKT_dd/_MM/_yyyy`.
   - **Biên bản công khai và bàn giao dự thảo biên bản kiểm tra (Mẫu 15/KTT)**: bắt buộc lấy ngày kết thúc kiểm tra (`Ngay_ket_thuc`, hồi 16 giờ 30), không dùng `Ngay_ky_BBKT`.
   - Rà soát 2 bảng cuối hồ sơ (Bảng tiến trình kiểm tra dòng 1 và Bảng danh mục pháp lý dòng 08) bảo đảm cột số quyết định là `So_QDKT` (không để lọt `Ke_toan_truong`), và trang "Quyết định đã giao trực tiếp..." nằm trước trang Tờ trình ban hành QĐ XPHC.

## Bẫy

- Điền BBXN nhầm sang kiểu BBKT (thêm TNTT/truy thu) làm lệch phôi.
- Tách ĐVT sang dòng riêng hoặc bỏ tab ~8931.
- Đồng bộ QĐ từ bản TONG cũ hơn bản tay vừa canh.
- Normalize NĐ 30 hàng loạt lên biên bản/kế hoạch/báo cáo (phá floating, giãn dòng).
- Thay checkbox BCGS mà reset hết ô đã tích.
- Dùng lại Wingdings hoặc đặt ô checkbox ở đầu chữ - chuẩn từ 2026-10-27 là ☐/☑ Unicode nằm sau chữ.
- BBXN trưởng đoàn chỉ ghi 1 chỉ tiêu/năm hoặc tách 2 chỉ tiêu thành 2 bảng riêng - phải là 1 bảng, TT 1/2 (trừ khi phân công vụ đã có thêm chỉ tiêu trên phôi).
- Gạch đầu dòng `-` trước tên chỉ tiêu trong BBXN/BBKT - phôi không gạch đầu dòng.
- Xóa nhầm `Bang tinh 2021-2025.xlsx` / PDF đã ký khi dọn backup.
- Cộng tổng `TINH PHAT` khi sheet đã gom chậm nộp GTGT vào dòng TNDN rồi cộng lại ở dòng thu hồi hoàn; lấy sổ.
- In truy thu TNDN năm ưu đãi bằng số trước miễn giảm; thiếu 2 dòng miễn giảm / còn phải nộp trên BBKT.
- Tự thêm chỉ tiêu vào BBXN khi user đã bổ sung khối GTGT.
- Bỏ sót số tài khoản trên Quyết định thu hồi hoàn.
- Sửa TONG HOP khi 3 nguồn lệch mà chưa hỏi user.
- Đọc DTCHEP chỉ bằng `data_only=True` thì không phân biệt được ô công thức với số gõ tay: một ô chênh lệch rất lớn nhập tay (vd `DTCHEP!E372` vụ Sơn Tiền Hải, -826.764.409 đồng) lọt qua không ai biết. Ngược lại, cũng KHÔNG được dừng đổ số hay bỏ năm đó vì ô gõ cứng - user chốt đây chỉ là cảnh báo mềm.
- Dùng nhầm tên cũ `chi phí quản lý kinh doanh` thay vì `chi phí quản lý doanh nghiệp` làm lệch với danh mục luật định.
- Để trống hoặc gạch ngang Mục III Nghĩa vụ NSNN ở hồ sơ giải thể: vụ giải thể bắt buộc phải chốt đủ số phát sinh phải nộp các năm để CQT khóa mã số thuế.
- Coi "điền xong số" là xong mà bỏ rà thể thức: vụ giải thể/hoàn thuế lập từ phôi khác hay còn khoảng ký 2-3 dòng, dòng `Trấn Biên, ngày tháng năm` mất `2026`, `Số` chưa canh dưới `sở`.
- Canh `Số` bằng cách đổi `LeftIndent` mà **không xóa 16-21 space đầu dòng** của phôi: indent đúng nhưng chữ vẫn lệch phải. Xóa whitespace đầu dòng trước, rồi mới set indent.
- Tin `Range.Information(5)` sau khi vừa sửa indent trong cùng session Word: giá trị không cập nhật (kể cả Repaginate, kể cả mở lại). Tính indent = x(chữ `SỞ`) - (x(đầu đoạn `Số`) - indent cũ) rồi set một lần, không đo lặp.
- `ExportAsFixedFormat` trên file ổ Google Drive (G:) treo vô hạn - copy về local trước nếu cần PDF, hoặc bỏ bước PDF.
- Script giảm dòng ký nhắm "lần khớp đầu tiên": tài liệu có nhiều khối cùng chức danh, phải nhắm đúng khối rớt trang (thường là khối cuối).
- Đoạn `Hôm nay, hồi 8 giờ 00 ngày DD/MM/YYYY` thường tách nhiều `w:t` (`Hôm nay, hồ` / `i ` / `8` / ` giờ` / `00`). Replace chuỗi liền sẽ miss; replace hàng loạt ngày ký BBKT sẽ đè nhầm ngày mở Báo cáo kết quả. Đổi ngày báo cáo theo ngữ cảnh (Tổ Kiểm tra / 8 giờ) riêng, trước khi đổi hàng loạt ngày BBKT.
- Ghi một dòng QLDN gộp lương, hóa đơn và chi phí khác trong cùng `*/`; thiếu `gồm:` và hai dòng `+`. Năm GTGT = 0 mà vẫn bịa `*/ Thuế GTGT đầu vào ... 0 đồng`.
- Gắn nhầm GTGT của năm khác vào năm GTGT = 0 (vd 2021 dính 1.363.636 của HĐ 2022).
- CPTC số dư lẻ TK 6358 vẫn ghi lãi vay; BBKT phải khớp BBXN TV (`cộng sai số học`).
- Word COM `ComputeStatistics` / `ExportAsFixedFormat` trên file ổ G: treo; copy về `%TEMP%` rồi đếm.

## Kiểm chứng

- Mỗi năm trong thời kỳ có đủ khối năm + bảng (nếu có số) + `*/` đúng loại (`Giải trình số liệu chênh lệch qua kiểm tra:` + `*/` hoặc `*/ Không chênh lệch.`).
- BBXN trưởng đoàn mỗi năm: 1 bảng, TT 1 = QLDN, TT 2 = bán hàng (hoặc đúng số chỉ tiêu phân công vụ); tên chỉ tiêu không gạch đầu dòng.
- BBXN không có dòng truy thu TNDN; BBKT năm chênh có `=>Thuế TNDN truy thu`.
- Năm có miễn giảm TNDN: bảng BBKT đủ 2 dòng miễn giảm và còn phải nộp; truy thu = số sau miễn giảm.
- Tổng truy thu + chậm nộp + phạt + thu hồi hoàn khớp sổ.
- Báo cáo cuối lượt có dòng `[LƯU Ý NGHIỆP VỤ]` cho từng ô chênh lệch gõ cứng (nếu có), đã ghi nhận vào `wiki/_open-questions.md`, và các ô đó vẫn đã được đổ số đầy đủ vào biên bản.
- Mục III Nghĩa vụ NSNN vụ giải thể có đầy đủ số phát sinh các năm.
- Tên chỉ tiêu chi phí QLDN trên toàn bộ hồ sơ thống nhất là "Chi phí quản lý doanh nghiệp".
- BBXN bảng số liệu chỉ có chỉ tiêu phân công (không đưa dòng GTGT vào bảng); khi loại hóa đơn có thuế GTGT tương ứng thì có câu giải trình GTGT theo mốc `01/07/2025` (TT 26/2015 trước 01/07/2025; NĐ 181/2025 từ 01/07/2025). BBKT bảng năm không còn Doanh thu/Giá vốn/TNTT/khối GTGT; truy thu TNDN đứng trước GTGT; không có bảng lương trong BBKT; Phụ lục hóa đơn 8 cột, ngày khớp bảng kê gốc, tách PL theo năm (hoặc theo chuyên đề khi BH và QLDN cùng có HĐ); không còn `MERGEFIELD` dính sau số đã điền.
- Không còn switch `\# "#,##0"` hoặc `\@ "dd/MM/yyyy"` trong toàn bộ `TONG HOP.docx`; số tiền hiển thị chuẩn `#.##0`; ngày Biên bản làm việc giám sát hiển thị chuẩn `dd/MM/yyyy`; Mẫu 15/KTT (công khai và bàn giao dự thảo BBKT) hiển thị đúng `Ngay_ket_thuc`.
- Năm có loại lương: BBXN trưởng đoàn có bảng NLĐ, cộng khớp `LOẠI LƯƠNG`, CCCD đúng năm.
- QĐ thu hồi hoàn có STK nếu hồ sơ/sổ đã có số TK.
- Checkbox BCGS toàn bộ là ☐/☑ Unicode sau chữ, không còn Wingdings/`□`; mục 9 đủ 3 ô.
- Hai file QĐ riêng khớp khối trong TONG HOP và mỗi file 1 trang.
- Ngày công bố/báo cáo khớp sổ (hoặc đúng số user chốt).
- Mọi khối ký: chức danh và tên cùng một trang (Word `Information(3)` trùng nhau), khoảng cách 5 dòng (hoặc 4/3 nếu đã phải giảm để cùng trang).
- Mọi quyết định: `Số` dưới `sở`, các `Điều` đậm. Dòng địa danh: dự thảo chưa có số thì để trống ngày, tháng, năm; QĐ đã có số trên sổ thì điền đầy đủ theo sổ (canh giữa).
- Thư mục vụ không còn `*.bak*` / `*_backup*` sau bước dọn; còn đủ file live.

## Nối skill

1. `nhap-bang-tinh-tu-bao-cao-hdkd` - điền KQKDSXKD từ PTDN02/BCTC.
2. `boc-tach-bang-tinh-phan-tich` - tỷ lệ + Mục III/IV DI-01.
3. **`dien-bien-ban-tu-bang-tinh`** (skill này) - BBXN/BBKT + QĐ + ngày + dọn.
4. `ho-so-kiem-tra-ke-hoach` - font/checkbox/lint/xuất trọn gói / NĐ 30 cho hành chính.

## Lịch sử (tự học)
- [2026-11-06] Lượt 06/11/2026, làm theo skill cũ sẽ cộng trùng chậm nộp GTGT từ TINH PHAT, in TNDN 2026 trước miễn giảm, và có thể thêm chỉ tiêu vào BBXN. User chốt 4 điểm: sổ 48.899.062, 2 dòng ND398 trên BBKT 2026, giữ BBXN GTGT, STK trên QĐ thu hồi hoàn. Bổ sung bước đối chiếu 3 nguồn, các bẫy đó, và kiểm chứng.
- [2026-11-06] Vụ Sơn Tiền Hải (GT giải thể): điền số xong nhưng hồ sơ vẫn thiếu chuẩn thể thức (khoảng ký 2-3 dòng, mất `năm 2026`, `Số` chưa canh). Bổ sung mục 4 rà thể thức, 5 bẫy về canh `Số`/đo Word COM/PDF trên G:, và 2 điểm kiểm chứng khối ký + quyết định.
- [2026-11-09] Vụ Tâm Hoàng Phát: sổ đã có ngày ký BBKT 12/11 nhưng AR14 còn chậm nộp tính đến 30/10. Lấy TINH PHAT (4.747.340) vì khớp ngày BBKT; không dùng 4.670.434. Đoạn mở Báo cáo kết quả bị tách run nên replace `30/10` hàng loạt suýt đổi nhầm thành ngày BBKT.
- [2026-11-11] Vụ Sơn Tiền Hải: Bổ sung quy tắc Hardcoded Data Check trên sheet DTCHEP dạng cảnh báo mềm (non-blocking warning). Khi phát hiện ô chênh lệch lớn là số gõ cứng không công thức / không sheet chi tiết (như DTCHEP!E372 = -826.764.409 đồng): hệ thống xuất dòng LƯU Ý NGHIỆP VỤ trong báo cáo và ghi vào wiki/_open-questions.md để đoàn kiểm tra chủ động chuẩn bị chứng từ, tuyệt đối không dừng luồng đổ số. Thống nhất tên 'Chi phí quản lý doanh nghiệp' (thay cho QLKD) và bổ sung quy chuẩn điền Mục III nghĩa vụ NSNN 5 năm cho hồ sơ giải thể.
- [2026-11-13] Định vị rõ vai trò Tầng 2 trong Mô hình Hybrid 2 tầng: Word Mail Merge (Tầng 1) chỉ điền thông tin chung và số tổng 1-1. Bắt buộc phải chạy skill này (Tầng 2) để bóc tách DTCHEP đổ chi tiết vào khung 2 dòng Trưởng đoàn (1. Chi phí quản lý doanh nghiệp, 2. Chi phí bán hàng), Thành viên (Chi phí tài chính), Mục III NSNN và quét sạch 100% số liệu mẫu cũ của phôi.

- [2026-11-25] Chốt: dự thảo QĐ bỏ trống cả dòng địa danh; trường hợp còn lại điền đủ. Thêm cảnh báo phân công khi Bảng tính có QLDN và bán hàng riêng mà sổ phân công QLKD.
- [2026-12-06] Vụ Phát Hoàng Long: user phải nhắc 6 lượt sửa BBXN/BBKT. Chốt thành mặc định: BBXN bỏ hẳn GTGT; bảng NLĐ lương trong BBXN trưởng đoàn, bỏ Phụ lục 02, CCCD theo năm; BBKT bỏ DT/GV/TNTT/GTGT, câu "thu nhập chịu thuế... nguyên nhân:" chép từ BBXN, TNDN trước GTGT, cỡ 13, kết luận theo phôi; căn cứ 2025 đủ ngày; sổ đổi số thì không sửa TONG HOP.
- [2026-12-06] Vụ Thành Sen: bổ sung giải trình thuế GTGT đầu vào tương ứng khi loại hóa đơn theo mốc 01/07/2025 (TT 26/2015 vs NĐ 181/2025); câu loại lương chuẩn "không đúng quy định"; không tự điền GTGT vào bảng Mục III trên Word khi QHNS không có; Phụ lục hóa đơn thêm cột Mặt hàng, giữ nguyên ngày bảng kê công ty gửi (không cộng 7 giờ), tách Phụ lục 01 (bán hàng) và Phụ lục 02 (QLDN); gỡ toàn bộ switch `\#` và `\@` gây lỗi định dạng tiền và đảo ngày BBLV giám sát trang 32; chốt Mẫu 15/KTT (công khai và bàn giao dự thảo BBKT) cùng ngày `Ngay_ket_thuc`.
- [2026-12-15] Vụ Thanh Thanh Phương: user phải nhắc vì BBXN TV/TD thiếu tiêu đề `Giải trình số liệu chênh lệch qua kiểm tra:` trước `*/`. Chốt mặc định mới: lương và khấu hao ghi `do Công ty hạch toán chi phí không tương ứng với doanh thu`; hóa đơn có thuế GTGT ghi `do Công ty hạch toán chi phí không phục vụ hoạt động sản xuất kinh doanh, có phụ lục đính kèm`; tách `*/` QLDN và `*/` bán hàng xuống hàng riêng; bảng số liệu cỡ 11; số âm trong ngoặc đơn; BBKT thêm dòng Chuyển lỗ dưới Thu nhập chịu thuế khi DTCHEP có số; không kê `Thuế TNDN truy thu 0 đồng`.
- [2026-12-15] Cùng vụ, user chốt mẫu QLDN hai nhóm: `*/ Chi phí quản lý doanh nghiệp giảm X đồng, gồm:` rồi `+` lương+KH (không tương ứng doanh thu) rồi `+` phần còn lại (không phục vụ HĐSXKD, `Chi tiết phụ lục đính kèm`). Năm chỉ một nhóm thì không dùng `gồm:`. Ngay dưới nhóm hóa đơn, nếu DS LOAI CP có thuế GTGT > 0 thì thêm `*/ Thuế GTGT đầu vào được khấu trừ giảm tương ứng là ...` theo mốc 01/07/2025; GTGT = 0 thì không bịa dòng 0. BBKT chép nguyên văn khối này.
- [2026-12-15] Cùng vụ, user chốt sửa leftover: không thêm bảng lương vào biên bản; phụ lục HĐ+GTGT 8 cột tách theo năm (PL01=2022, PL02=2023, ngày HĐ 0013467 giữ 10/01/2021); CPTC 2025 171đ thống nhất `cộng sai số học`; gỡ MERGEFIELD/số trùng; QĐGS điền từ sổ (8346, 12/12/2026); đếm trang BBKT trên copy local.
- Giải trình chi phí loại (BBXN và BBKT): chỉ khoản CÓ hóa đơn ghi "không phục vụ hoạt động sản xuất kinh doanh" (khớp Bảng kê hóa đơn không hợp lệ); mọi khoản KHÔNG có hóa đơn gộp vào "không tương ứng với doanh thu". Kiểm tra: số dòng "không phục vụ" = tổng Bảng kê cùng năm, cùng loại chi phí. NGOẠI LỆ chi phí tài chính (lãi vay, lãi chậm trả): luôn ghi "do Công ty hạch toán chi phí lãi không phục vụ hoạt động sản xuất kinh doanh", KHÔNG dùng "không tương ứng với doanh thu" (chốt 18/12/2026, vụ Vina Minh Phát).
