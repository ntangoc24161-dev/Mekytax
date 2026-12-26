---
name: Hồ sơ kiểm tra theo kế hoạch
description: 'Lập hồ sơ kiểm tra kế hoạch từ MAUTONG HOP: mô hình Hybrid 2 tầng, trộn trực tiếp từ 01_DA_BAN_HANH, chuẩn NĐ 30, checkbox ☐/☑ và xuất QĐ riêng.'
group: Tài chính
updated: '2026-12-26'
learned_updated: '2026-12-26'
---
## Khi nào dùng

- **Mặc định**: mọi yêu cầu lập hồ sơ đi, biên bản hoặc hồ sơ về cho công ty (bất kể diễn đạt là "lập hồ sơ", "soạn biên bản", "làm hồ sơ về"...) đều dùng phôi Mail Merge `templates/MAUTONG HOP.docx` (vụ kế hoạch, Loai_hinh = KH) hoặc `templates/MAUTONG HOP GIAI THE.docx` (vụ giải thể, Loai_hinh = GT) làm nền, không quay lại cách gõ tay hoặc script python-docx thay thế chữ cũ trừ khi người dùng yêu cầu rõ khác.
- Khi lập, xuất hoặc chuẩn hóa bộ hồ sơ kiểm tra thuế theo kế hoạch năm từ file phôi `MAUTONG HOP` hoặc `TONG HOP.docx`.
- Khi rà soát định dạng, chuẩn hóa font chữ Times New Roman và chuẩn hóa hệ thống ô đánh dấu (checkbox) trong Báo cáo giám sát.
- Điền số BBXN/BBKT từ Bảng tính, chèn ngày công bố/báo cáo, đồng bộ QĐ riêng sau canh tay, hoặc dọn bak: dùng skill `dien-bien-ban-tu-bang-tinh` trước (hoặc xen kẽ), rồi quay lại skill này để lint/xuất trọn gói.

## Chuẩn bị

- File `TONG HOP.docx` đang xử lý và file phôi mẫu `templates/TONG HOP CHUAN DINH DANG.docx`.
- Bản sao lưu backup trước khi can thiệp cấu trúc XML/run text của file docx.

## Quy trình

1. **Mô hình Hybrid 2 tầng lập hồ sơ kiểm tra**:
   - **Tầng 1 (Mail Merge tự động từ sổ theo dõi)**:
     + Nguồn trộn: Trộn trực tiếp từ sheet `01_DA_BAN_HANH$` của sổ `Danh sach kiem tra quyet toan pro.xlsm` qua Dòng 1 ẩn (**64 mã trường** chuẩn không dấu: 52 cột thông tin/tiền + 6 cột tiền bằng chữ tự động `=DocSo(...)` cột BA-BF + 6 cột phụ tách ngày `Ngay_bao_cao_dd/_MM/_yyyy`, `Ngay_QDKT_dd/_MM/_yyyy` cột BG-BL). Bãi bỏ hoàn toàn sheet đệm `DuLieuMerge`.
     + Phôi chuẩn `templates/MAUTONG HOP.docx`: Liên kết trực tiếp với bảng `01_DA_BAN_HANH$`, bảo toàn hệ thống thẻ `MERGEFIELD` chuẩn hóa không dấu (đã gỡ toàn bộ switch `\#` và `\@`).
     + Số QĐKT: Đồng bộ 100% bằng `{ MERGEFIELD So_QDKT }` trên cả nội dung văn bản lẫn 2 bảng danh mục cuối hồ sơ (mục 1 Bảng tiến trình kiểm tra và mục 08 Bảng danh mục hồ sơ tham gia ý kiến pháp lý; chấm dứt gán nhầm trường `Ke_toan_truong`).
     + Ngày tháng và tiền (QUY TẮC MỚI 2026-11-25 & 2026-12-06): xem mục "Quy tắc kỹ thuật Mail Merge" bên dưới. TUYỆT ĐỐI KHÔNG dùng switch `\@ "dd/MM/yyyy"`, `\@ "dd"/"MM"/"yyyy"` và `\# "#,##0"`.
     + Phân công Trưởng đoàn trong BBXN/BBKT: Dựng sẵn khung theo đúng phân công trên sổ (cột AA/AB).
     + Bảng tiêu đề chuẩn NĐ 30/2020/NĐ-CP: Mỗi tiêu đề chỉ có đúng 1 đường kẻ ngang dưới tên cơ quan ban hành (cột trái), 1 đường kẻ ngang dưới Tiêu ngữ `Độc lập - Tự do - Hạnh phúc` (cột phải), và 1 đường kẻ căn giữa dưới trích yếu văn bản. Xóa sạch các hàng trống đệm và các nét vẽ `v:line` / `v:shape #_x0000_t32` thừa lặp đường kẻ thứ 2 dưới Quốc ngữ hoặc cơ quan ban hành (lưu ý chỉ xóa nét lặp, không xóa nhầm đường kẻ căn giữa dưới trích yếu).
   - **Tầng 2 (Điền biên bản từ Bảng tính - `dien-bien-ban-tu-bang-tinh`)**:
     + Word Mail Merge chỉ giải quyết các trường thông tin chung và tổng tiền 1-1.
     + Bắt buộc chạy Tầng 2 để bóc tách số liệu ma trận nhiều năm từ `Bang tinh.xlsx` (sheet `DTCHEP`, `LOẠI LƯƠNG`, `TINH PHAT + CHAM NOP`) vào các bảng phân công của Trưởng đoàn, Thành viên trong BBXN, BBKT và Mục III Nghĩa vụ NSNN.
     + Thay thế và xóa sạch 100% số liệu mẫu cũ của phôi (13,7 tỷ, 78,4 triệu...).
2. **Bảo tồn phôi nghiệp vụ và chuẩn hóa văn bản hành chính**:
   - Áp dụng chuẩn Nghị định 30/2020/NĐ-CP cho Tờ trình, Quyết định kiểm tra (QĐKT), Quyết định giám sát (QĐGS):
     + Khoảng cách chữ ký trong cùng 1 ô: mặc định chức danh và họ tên người ký cách nhau 5 dòng (5 dòng trống). Nếu rớt sang trang mới thì tự động giảm xuống 4 dòng (chuẩn NĐ 30) để cùng trang in.
     + Dự thảo Quyết định (chưa ban hành): chữ 'Số' nằm thẳng dưới chữ 'sở' của dòng tiêu đề cơ quan; ký hiệu để khoảng trống dài `Số:              /QĐ-TCS3` (tuyệt đối không dùng mã tạm `DU_THAO-TRINH-KY`); ngày tháng căn giữa để trống toàn bộ ngày, tháng và năm `Trấn Biên, ngày       tháng       năm      ` (không giữ năm cố định); các Điều 1, 2, 3... tô đậm.
     + **Quy tắc ngày/năm (chốt 2026-11-25):** (1) Mọi DỰ THẢO quyết định (QĐKT, QĐGS, QĐ XPHC... chưa có số) để trống số và toàn bộ dòng địa danh `Trấn Biên, ngày       tháng       năm      `. (2) Mọi trường hợp còn lại (QĐ đã có số trên sổ, giấy giao quyết định, biên bản, báo cáo, hồ sơ về) điền đầy đủ số, ngày, tháng, năm lấy từ sổ (`So_QDKT`, `Ngay_QDKT`, `So_QDGS`, `Ngay_cong_bo`...), không để `......` hay trống.
     + Quy tắc sau ban hành: khi QĐKT/QĐGS đã có số và ngày chính thức thì không cập nhật hay ghi đè lại số/ngày đó ở các lần xử lý sau; chỉ cập nhật nội dung và số liệu nếu có thay đổi.
     + Căn cứ Quyết định 1377/QĐ-CT chốt thống nhất ngày 30/06/2025 (năm 2025, không dùng 2026).
   - Giữ nguyên cấu trúc, bảng biểu và nội dung phôi gốc cho Biên bản kiểm tra (BBKT), Biên bản xác nhận số liệu (BBXN), Kế hoạch và Báo cáo giám sát:
     + BBXN Trưởng đoàn: đánh số TT 1 và 2 cho Chi phí quản lý doanh nghiệp và Chi phí bán hàng, không dùng gạch đầu dòng ở tên chỉ tiêu; có chênh lệch thêm dòng `Giải trình số liệu chênh lệch qua kiểm tra:` rồi xuống hàng `*/ [nội dung]`; không chênh lệch ghi `*/ Không chênh lệch` (viết thường).
     + BBKT: giữ nguyên khối giải trình có sẵn của phôi, không chèn thêm khối giải trình trùng lặp.
3. **Rà soát font chữ toàn diện**:
   - Quét và chuyển toàn bộ các đoạn văn bản (run) bị lẫn Calibri sang font Times New Roman tường minh.
4. **Chuẩn hóa Checkbox trong Báo cáo giám sát**:
   - Checkbox đặt ở vị trí nằm SAU nội dung chữ.
   - Sử dụng ô vuông Unicode hiện đại: ô trống dùng `☐` (U+2610), ô đã chọn dùng `☑` (U+2611).
   - Gỡ bỏ hoàn toàn các nét vẽ X thủ công (VML pict/shape đè lên ô).
   - **Đối chiếu bản cũ và phôi**: Mục 1 đến 8 đánh dấu theo kết quả giám sát; Mục 9 đánh dấu `☑` ở cả hai dòng 'Có thực hiện kiểm tra' và 'Không có thông tin thu thập từ bên ngoài'.
5. **Đồng bộ và xuất file 1-Click**:
   - Tự động xuất 02 file QĐKT và QĐGS độc lập (khống chế chuẩn 1 trang A4).
   - Lưu toàn bộ các biểu mẫu nghiệp vụ trong `TONG HOP.docx`, dọn dẹp các file bak thừa.
   - **Tự động chuyển trạng thái sổ theo dõi và di chuyển thư mục**: Khi tạo xong bộ hồ sơ đi (trình ký), tự động cập nhật sổ `Danh sach kiem tra quyet toan pro.xlsm` chuyển hồ sơ sang sheet `01_DA_BAN_HANH` (trạng thái `1. Đã ban hành`) và đồng thời di chuyển thư mục công ty sang thư mục `1. TD` (đặt STT nối tiếp), không cần chờ có số QĐKT chính thức và không hỏi lại người dùng.
   - **Chỉ lưu trên D (chốt 2026-12-26)**: chỉ đọc và ghi trên `D:\01. Cong tac kiem tra`; không chép sang Drive G, trừ khi user yêu cầu rõ trong lượt đó.
6. **Kiểm định chất lượng trước xuất xưởng (Pre-flight Lint)**:
   - 100% Times New Roman, bảo toàn trạng thái checkbox `☐`/`☑` sau chữ, không còn nét vẽ VML thừa, chữ ký không rớt trang in, giữ nguyên 7 khung floating table (`tblpPr`).

## Quy tắc kỹ thuật Mail Merge (chốt 2026-11-25, đã sửa bằng thực chiến vụ T&T Biên Hòa)

**Phía sổ `Danh sach kiem tra quyet toan pro.xlsm` (làm TRƯỚC khi trộn):**
1. Các cột ngày (`Ngay_cap_CCCD`, `Ngay_cap_DKKD`, `Ngay_QDKT`, `Ngay_cong_bo`, `Ngay_bat_dau`, `Ngay_ket_thuc`, `Ngay_ky_BBKT`, `Ngay_bao_cao`, `Ngay_QDXPHC`) phải là **ngày thật** (không phải chữ như `13/11/2026`, `12.08.2021`, `<tab>21/09/2026`), định dạng ô `dd/mm/yyyy`. Ô công thức `=AHxx` giữ nguyên. Với kết nối `IMEX=1`, Word sẽ nhận chuỗi `dd/MM/yyyy` đúng ngay từ nguồn.
2. Các cột tiền (cột AN đến AY: truy thu đến giảm khấu trừ) định dạng `#.##0` (hiện `17.850.636`). Đặt đúng chuỗi này, không đặt `#.##0,0` (sẽ hiện `17850636,0`).
3. Sửa sổ bằng Excel COM (giữ macro/công thức); sổ đang mở trong Excel thì bị khóa ghi, phải nhờ user đóng trước.
4. Trước khi lập hồ sơ, kiểm tra các cột mốc ngày của vụ đã có dữ liệu, nhất là `Ngay_cong_bo` (hay bị trống). Trống thì hỏi user rồi ghi vào sổ, không tự bịa.

**Phía TONG HOP.docx:**
1. Tên MERGEFIELD phải đúng tên không dấu của Dòng 1 ẩn (`Ten_NNT`, `Giam_doc`, `So_QDKT`...). Tên có dấu cũ (`Tên_công_ty`, `TĐ`, `GĐ`) làm Word chỉ hiện `«...»`. Sau khi sửa, quét: không còn trường nào ngoài danh sách cột.
2. Bật `viewMergedData`; `activeRecord` = số thứ tự bản ghi (dòng Excel trừ 1 dòng tiêu đề ẩn: dòng 18 thì bản ghi 17); `table val` khớp tên bảng `01_DA_BAN_HANH$` trong câu SQL; đường dẫn nguồn phụ phải là ổ `G:` (không để `D:\`).
3. **Trường ngày đầy đủ**: chỉ `{ MERGEFIELD Ngay_xxx }`, KHÔNG gắn `\@ "dd/MM/yyyy"` (Word đọc nhầm tháng/ngày từ chuỗi IMEX, ví dụ đảo `11/12/2026` thành `12/11/2026` trên Biên bản làm việc giám sát trang 32). **Trường tiền**: chỉ `{ MERGEFIELD ... }`, KHÔNG gắn `\# "#,##0"` (sinh lỗi `3711345,  0`). Khi Python cập nhật giá trị hiển thị sẵn (cached text) trong trường trộn, bắt buộc format tiền `#.##0` (dấu chấm hàng nghìn, vd `3.711.345`) và ngày `dd/MM/yyyy`.
4. **Ngày tách `dd` / `MM` / `yyyy`**: dùng trực tiếp 6 cột phụ trên sổ (`Ngay_bao_cao_dd`, `Ngay_bao_cao_MM`, `Ngay_bao_cao_yyyy` từ cột BG-BI cho Báo cáo kết quả kiểm tra, Báo cáo nội dung giám sát, Biên bản làm việc giám sát; `Ngay_QDKT_dd`, `Ngay_QDKT_MM`, `Ngay_QDKT_yyyy` từ cột BJ-BL cho Kế hoạch giám sát). Tuyệt đối không dùng switch `\@ "dd"` / `\@ "MM"` / `\@ "yyyy"` trên trường ngày gốc.
5. Mở Word bằng COM để thử Mail Merge trên file ở ổ `G:` hay treo: chỉ kiểm chứng bằng đọc XML + đọc dữ liệu qua OLEDB; luôn dặn user tự mở Word, bấm Yes ở hộp SQL, đóng Excel trước. Không hiểu nguyên nhân thì lùi về ngày tĩnh, đừng để user bị bắt chọn lại bảng.

**Bảng ánh xạ ngày (user chốt):**

| Văn bản | Trường |
| :--- | :--- |
| Công bố QĐKT, giấy giao quyết định, biên bản phân công | `Ngay_cong_bo` |
| BBXN số liệu (TV 15h00, TĐ 16h00), **Biên bản công khai và bàn giao dự thảo BBKT (Mẫu 15/KTT, 16h30)** | `Ngay_ket_thuc` |
| Báo cáo kết quả kiểm tra, báo cáo nội dung giám sát, biên bản làm việc giám sát (Mẫu 04-TTKT) | `Ngay_bao_cao` (tiêu đề dùng `Ngay_bao_cao_dd/_MM/_yyyy`) |
| Kế hoạch giám sát | `Ngay_QDKT` (tiêu đề dùng `Ngay_QDKT_dd/_MM/_yyyy`) |
| BBKT chính thức (Mẫu 14/KTT, ký) | `Ngay_ky_BBKT` |

Không dùng nhầm `Ngay_ky_BBKT` cho Mẫu 15/KTT (Biên bản công khai và bàn giao dự thảo biên bản kiểm tra phải cùng ngày với ngày kết thúc `Ngay_ket_thuc`).

**Phân công đoàn theo sổ (chốt 2026-11-25):** nguồn duy nhất là cột `Phân công trưởng đoàn` (AA) và `Phân công thành viên` (AB) của sổ `Danh sach kiem tra quyet toan pro.xlsm`, không dùng mặc định cứng.
- Mỗi người được phân công N nội dung thì BBXN của người đó có N dòng chỉ tiêu mỗi năm (TT 1..N), tách riêng từng nội dung. Ví dụ Trưởng đoàn phụ trách `Chi phí quản lý doanh nghiệp` và `Chi phí bán hàng` thì tách 2 dòng; phụ trách 1 nội dung thì 1 dòng.
- Ngoại lệ do user dặn theo vụ (vd gộp bán hàng vào quản lý kinh doanh thành một dòng) ghi trong memory của vụ và được ưu tiên hơn quy tắc tách dòng.
- Tên chỉ tiêu lấy đúng chữ trên sổ; phôi và biên bản phải khớp, không dựng khung cố định "1. QLDN, 2. Bán hàng".

**Nội dung và định dạng khi đổ số:**
- Phân tích Mục III DI-01 và bảng biên bản chỉ theo **nội dung kiểm tra được phân công** (vd chỉ chi phí và chi phí tài chính, bỏ giá vốn nếu không kiểm tra). Chi phí quản lý (QLDN hoặc QLKD) = chi phí bán hàng + chi phí quản lý doanh nghiệp, ghi thành **một dòng**, không đưa dòng chi phí bán hàng riêng khi user dặn. Tên chỉ tiêu theo đúng **chốt của vụ** (vụ T&T giữ `Chi phí quản lý kinh doanh`, vụ khác `quản lý doanh nghiệp`): hỏi hoặc đọc memory của vụ, không tự đổi.
- Mục "Báo cáo kết quả hoạt động kinh doanh" (PHÂN TÍCH THÔNG TIN, mục III.1.a): chỉ bóc tách tỷ lệ các chi phí thuộc nội dung kiểm tra trên sổ (vd CPQLKD, CPTC, Chi phí khác mã 32 nếu được phân công). Không nêu tỷ lệ chỉ tiêu không phân công (vd giá vốn). Chốt 2026-12-09 vụ Vina Minh Phát nói "các chi phí khác như giá vốn nếu không phân công"; không hiểu thành cấm tỷ lệ chỉ tiêu `Chi phí khác` khi sổ đã giao nội dung đó.
- Điều 1 của Quyết định kiểm tra: mỗi nội dung kiểm tra một dòng, đầu dòng `- `, không gộp bằng dấu chấm phẩy trên một dòng (chốt 2026-12-09). Phôi trộn từ trường `Noi_dung_KT` của sổ nên vẫn ra một dòng; cần cách tách trước khi trộn (chưa chốt).
- Công thức DTCHEP chỉ lấy dòng QLDN (KQKDSXKD dòng 21) chưa cộng bán hàng: nếu bán hàng > 0 phải sửa công thức hoặc cộng tay, báo user.
- Năm chênh lệch: đọc **DTCHEP cột chênh lệch** (E) chứ không chỉ KQKDSXKD; vd CPTC bị loại 100% thì số kiểm tra = 0, chênh lệch = -số báo cáo, giải trình đúng mẫu `*/ ... Căn cứ ...` (BBXN không ghi thuế truy thu).
- Mục III NSNN: lấy từ sheet **QHNS** của Bảng tính (vd `QHNS 970`) đủ cột (3) kỳ trước, (4) phát sinh báo cáo, (5) qua kiểm tra, (6) đã nộp, (7) còn phải nộp; số đã nộp gộp cả nợ năm trước là đúng. Không tự điền số không có trong sheet.
- Cỡ chữ: nội dung 13, bảng số liệu các năm 12, tiêu đề 14, phần còn lại giữ như phôi; Times New Roman toàn file; bỏ dòng trắng thừa giữa các bảng năm. **Riêng BBKT (chốt 2026-12-04) và bảng BBXN (chốt 2026-12-06): cỡ 13, kể cả bảng số liệu và bảng người lao động.** Bố cục BBXN/BBKT chi tiết: skill `dien-bien-ban-tu-bang-tinh`, mục "Bổ sung 2026-12-04".
- Số QĐKT/QĐGS/ngày QĐ đã có trên sổ: điền ngay, không để trống (chỉ dự thảo chưa có số mới để trống).
- Khi thay chữ trong dòng Word, giữ nguyên `rPr` (nghiêng, cỡ) và `xml:space="preserve"`; không ghi lại cả đoạn bằng một run mới (làm mất nghiêng và dính `số7516`).
- **Công văn cam kết doanh thu, chi phí và tiền lương** (khi user yêu cầu): thêm cuối TONG HOP, trang riêng, từ `templates/MAU CAM KET DOANH THU VA CHI PHI.docx`; đổi tên công ty, MST, địa chỉ, người ký sang trường Mail Merge; số văn bản và ngày để trống cho DN điền. Phôi đã gắn trường sẵn: chép khối cam kết cuối TONG HOP vụ T&T Biên Hòa (`1. TD\12. TT_BIEN_HOA_3603883505`), đổi địa danh dòng ngày theo phường trụ sở. **Chốt 2026-12-04 (vụ Phát Hoàng Long):**
  + `Kính gửi: Thuế cơ sở 3 Thành phố Đồng Nai` (không ghi "Phường ..."), có 1 dòng trống trên và dưới.
  + **Ngành nghề kinh doanh chính** viết tĩnh theo nhóm mặt hàng chính trên HĐĐT/bảng kê bán ra cả thời kỳ (loại HĐ hủy/thay thế, gom nhóm, bỏ nhóm lẻ tẻ < ~1%), vd `Kinh doanh ván dăm gỗ và viên nén gỗ.` KHÔNG dùng trường `Nganh_nghe` của sổ (ngành đăng ký, hay sai thực tế).
  + **Bỏ hẳn câu mô tả hàng hóa** "Trong thời gian kinh doanh, ngành nghề kinh doanh chính của Công ty là... Do đó, hàng hóa, dịch vụ mua vào, bán ra chủ yếu là...". Địa chỉ dài làm rớt chữ ký sang trang mới: giãn dòng thân 1.0, sau đoạn 1pt, ô chữ ký giãn đơn; đoạn trống cuối file cỡ 1pt để khỏi sinh trang trắng; kiểm bằng Word trên bản sao tạm.

## Hồ sơ về (chốt 2026-12-04, vụ Phát Hoàng Long)

- **Phôi:** dựng hồ sơ từ `templates/MAUTONG HOP.docx`, kể cả khi user chỉ định "lấy mẫu vụ X" thì chỉ lấy bố cục/câu chữ nghiệp vụ của vụ X, còn người ký, căn cứ giao quyền, ô ý kiến lãnh đạo lấy theo MAUTONG HOP. Vụ PHL chép nguyên phôi Vạn Phát Thành nên mang theo người ký cũ và QĐ giao quyền cũ, user phải sửa tay.
- **Người ký hồ sơ về** (tờ trình XPHC, QĐ XPHC...): Phó Trưởng Thuế cơ sở **Nguyễn Thị Lệ An** (như MAUTONG HOP). Không giữ tên người ký của vụ mẫu.
- **Căn cứ giao quyền xử phạt** trên QĐ XPHC: `Quyết định số 7935/QĐ-TCS3 ngày 01/12/2026` (thay 2956/QĐ-GQXP ngày 01/6/2026) cho QĐ XPHC ban hành từ 01/12/2026.
- **Tờ trình ban hành QĐ XPHC**, mục ý kiến phê duyệt của Lãnh đạo Thuế cơ sở: thay dòng chấm bằng 2 dòng `- Nhất trí với ý kiến đề xuất của bộ phận giải quyết ☐` và `- Ý kiến khác: ....` (giống tờ trình hồ sơ đi), tờ trình vẫn gọn 1 trang.
- Kết luận BBKT, báo cáo kết quả, QĐ XPHC: số tiền là trường trộn từ sổ; không gõ cứng số.
- **Chốt 2026-12-06:** phôi `MAUTONG HOP.docx` đã đổi căn cứ giao quyền sang 7935/QĐ-TCS3 ngày 01/12/2026 và có sẵn 2 dòng ý kiến lãnh đạo ở tờ trình XPHC. Người ký mới trong phôi là Nguyễn Thị Lệ An; riêng QĐKT/QĐGS **đã ký** bằng tên khác (vd PHL 7592, 7593 do Phạm Đồng Xuân ký) thì giữ đúng người đã ký ở hồ sơ đi.
- **Xưng hô trong BBXN** (cả trưởng đoàn và thành viên): thống nhất `Ông/Bà`. QĐKT và QĐ XPHC giữ `Ông (Bà)` / `ông (bà)` như phôi.
- **Email Phó Trưởng Thuế cơ sở Nguyễn Thị Lệ An** (tài liệu Những điều NNT cần biết): `ntlan13@gdt.gov.vn` (không phải `ntlan@`).
- **Mẫu cam kết:** địa chỉ là trường trộn `Dia_chi` (giá trị sổ đã kèm "Thành phố Đồng Nai", không gõ thêm). Dưới "GIÁM ĐỐC CÔNG TY" có 4 dòng trống (sau đoạn 0) rồi trường trộn `Giam_doc` (in đậm). Phôi để giãn đoạn mặc định 5pt để gọn 1 trang; địa chỉ dài làm rớt chữ ký thì xử lý như dòng cam kết ở trên.
- **Biên bản giao nhận hồ sơ (chốt 2026-12-06):** **Bên bàn giao (Đoàn kiểm tra)** = trường trộn `Truong_doan` / `Chuc_vu_TD`. **Bên nhận bàn giao** giữ chữ cố định `Nguyễn Thị Ánh Ngọc - Chức vụ: Kiểm tra viên` (người nhận lưu hồ sơ, không phải trưởng đoàn), khớp tên cố định dưới ô "ĐẠI DIỆN BÊN NHẬN".
- **Thứ tự trang tại khối Quyết định xử phạt VPHC (chốt 2026-12-06):** Trang xác nhận **"Quyết định đã giao trực tiếp cho «Ten_NNT» bị xử phạt..."** (kèm bảng ký Người nhận quyết định) phải đặt ngay sau bảng ký QĐ XPHC và **trước** trang **Tờ trình Lãnh đạo Thuế cơ sở 3** (ban hành QĐ XPHC). Phôi `templates/MAUTONG HOP.docx` và `templates/MAUTONG HOP GIAI THE.docx` đã chuẩn hóa thứ tự này.
- **Chức vụ đoàn** luôn là trường trộn `Chuc_vu_TD` / `Chuc_vu_TV` (cột W/Y của sổ), không gõ chữ cố định. Sổ ghi sai chức vụ thì báo user sửa sổ, không sửa tay trong Word.

## Cảnh báo bắt buộc báo user (không chặn đổ số)

- **Lệch phân công và Bảng tính:** Bảng tính có 2 dòng riêng chi phí quản lý doanh nghiệp và chi phí bán hàng (hoặc bán hàng khác 0) mà sổ phân công là `Chi phí quản lý kinh doanh`. Cảnh báo dạng: `[CẢNH BÁO PHÂN CÔNG]: Bảng tính có QLDN = X, bán hàng = Y, nhưng phân công ghi chi phí quản lý kinh doanh. Gộp thành một dòng (X+Y) hay tách hai dòng?` Chưa có trả lời thì tạm gộp X+Y một dòng và nêu rõ trong báo cáo. Bán hàng bằng 0 thì không cần cảnh báo.

## Bẫy

- Dùng switch `\@`/`\#` cho ngày và tiền trong MERGEFIELD, hoặc để cột ngày trong sổ là chữ: Word hiện số thứ tự `46339` hoặc `2804719,  0`.
- Đổ số xong mà bỏ sót đối chiếu DTCHEP với KQKDSXKD (vụ T&T: CPTC 2025 bị loại 100% nhưng biên bản ghi không chênh lệch).
- Dùng số mẫu cũ (78.475.200, 117.712.800 của Tâm Hoàng Phát) làm giải trình cho vụ khác.
- Gán cứng ô checkbox bằng Wingdings hoặc đặt ở đầu câu làm sai lệch phôi gốc mẫu giám sát.
- Để nguyên nét vẽ VML X khi đổi sang ô `☑` làm nét vẽ bị lệch đè lên chữ.
- Khoảng cách chữ ký 5 dòng cố định kéo dài ô làm rớt tên người ký sang trang mới (phải giảm xuống 4 dòng theo NĐ 30).
- Trộn thư trực tiếp từ sheet `01_DA_BAN_HANH` mà không có Dòng 1 ẩn mã trường chuẩn không dấu hoặc thiếu 6 cột tiền bằng chữ `=DocSo(...)`.
- Nghĩ rằng Mail Merge Tầng 1 đã điền xong toàn bộ mà bỏ qua Tầng 2: Mail Merge chỉ điền số tổng và thông tin chung 1-1, các bảng chi tiết ma trận nhiều năm trong BBXN, BBKT và Mục III NSNN vẫn giữ số liệu mẫu nếu không chạy `dien-bien-ban-tu-bang-tinh`.
- Đọc chốt 2026-12-09 thành "không nêu tỷ lệ Chi phí khác": vụ Nhất Vinh (21/12/2026) đã phân công Chi phí khác (mã 32) cho thành viên nhưng Mục III chỉ ghi số tuyệt đối 2023/2024, thiếu dòng tỷ lệ trên doanh thu.

## Kiểm chứng

- Mở file bằng Word: toàn bộ checkbox hiển thị rõ nét `☐`/`☑` nằm sau chữ, các khối ký nằm gọn trong 1 trang, QĐKT và QĐGS gói gọn đúng 1 trang A4.
- Hồ sơ sau khi hoàn thiện sạch 100% số liệu mẫu cũ (13,7 tỷ, 78,4 triệu...), khớp chính xác từng đồng với sheet `DTCHEP` và `TINH PHAT + CHAM NOP`.

## Lịch sử (tự học)
- [2026-10-07] Format lệch mẫu vì script ép `line_spacing=1.15` + `space_after=1pt` và gỡ floating header. Cách đúng: thao tác trên phôi, giữ nguyên spacing/floating, không normalize hàng loạt.
- [2026-10-08] Thống nhất nguyên tắc chuẩn hóa: Tờ trình, QĐKT, QĐGS và Quyết định xử phạt VPHC áp dụng chuẩn thể thức NĐ 30/2020/NĐ-CP; toàn bộ Biên bản, Kế hoạch, Báo cáo và Bảng xác nhận giữ nguyên 100% layout, bảng biểu, tab stop và khung Mẫu số của phôi gốc `MAUTONG HOP.docx`.
- [2026-10-08] Cập nhật bẫy over-normalization làm lệch trích yếu các biểu mẫu nghiệp vụ và bổ sung nguyên tắc phân tách rõ giữa biểu mẫu phôi gốc và văn bản hành chính NĐ 30 kèm các quy tắc format đơn lẻ.
- [2026-10-08] Biên bản xác nhận số liệu (TV/TD): mỗi năm theo phôi = **cùng một dòng** năm đậm + tab + `Đơn vị tính: Đồng` nghiêng cỡ nhỏ hơn (tab right ~8931 twips); không tách ĐVT ra dòng riêng. Phần nội dung ngoài bảng số liệu thống nhất cỡ 13, canh đều; mục `I. Nội dung kiểm tra` / `II. Kết quả kiểm tra` đậm. Bảng 5 cột từ DTCHEP; `*/` giải trình hoặc `*/ Không chênh lệch.`; không ghi TNTT tăng / thuế truy thu (thuộc biên bản kiểm tra). Căn cứ giải trình từ năm 2025: Điều 10 NĐ 320/2025/NĐ-CP và Thông tư 20/2026/TT-BTC.
- [2026-10-08] QĐKT: gạch VML trên dòng `TRƯỞNG THUẾ CƠ SỞ` canh giữa với dòng trên (không lệch phải như phôi thô); Điều 1 và các dòng nội dung canh đều, thụt đầu dòng 1 cm. QĐGS: đoạn `Căn cứ Quyết định kiểm tra số...` in nghiêng; nhãn `Điều 4.` tô đậm, phần còn lại thường.
- [2026-10-08] Người dùng chốt tay `TONG HOP.docx` VPT làm chuẩn hồ sơ sau: lưu `templates/TONG HOP CHUAN DINH DANG.docx`; câu loại CPTC đổi thành `không tương ứng doanh thu` + TT 96/2015 hoặc NĐ 320/2025; BBKT năm dạng `+Năm 20xx` + tab ĐVT; đủ mục III/IV. Không lấy bak-r4 làm chuẩn mắt.
- [2026-10-08] Rà soát font: gỡ Calibri lẫn trong Báo cáo kết quả / kết luận BBKT / header bảng; checkbox Báo cáo giám sát đổi từ `□` Unicode sang hộp Wingdings chuẩn (nhãn Times New Roman).
- [2026-10-08] Khi thay checkbox phải giữ trạng thái đã tích: Wingdings trống `\xa8`, đã chọn `\xfe`. Với VPT BCGS: tích Công bố đúng hạn, Báo cáo GS đúng hạn, Có giao tài liệu, Đúng thời hạn, Tốt, Không phản ánh, Không phát sinh, Có theo tiêu chí rủi ro/phân tích, Không có thông tin bên ngoài; mục 5 **không** tích ô `Không vi phạm`.
- [2026-10-08] Cập nhật quy trình chuẩn hóa checkbox trong Báo cáo giám sát: ngăn chặn lỗi reset toàn bộ ô đã tích chọn về ô trống khi thay thế ký tự sang Wingdings.
- [2026-10-27] Cập nhật chuẩn checkbox hiện đại ☐/☑ nằm sau chữ (bỏ Wingdings và nét vẽ VML X), tích 2 ô mục 9 Báo cáo giám sát, chuẩn canh chữ ký 5/4 dòng chống rớt trang, căn 'Số' dưới 'sở' và in đậm các Điều theo phản hồi thực tế từ user.
- [2026-11-11] Vụ giải thể trên nền kế hoạch (như Sơn Tiền Hải): Mục III Nghĩa vụ NSNN bắt buộc điền đủ số phát sinh các năm; rà soát thay thế triệt để cụm từ cũ 'chi phí quản lý kinh doanh' thành 'chi phí quản lý doanh nghiệp'; bổ sung văn bản từ chối nhận lại tiền nộp thừa nếu có.
- [2026-11-11] Thống nhất bộ quy tắc hoàn thiện thể thức hồ sơ đi và TONG HOP: (1) Căn cứ QĐ 1377/QĐ-CT chốt thống nhất năm 2025 (30/06/2025) cho toàn bộ phôi và script xuất văn bản; (2) Ngày tháng ban hành dự thảo QĐ để trống toàn bộ ngày, tháng, năm (bỏ năm 2026 cố định); (3) Ký hiệu dự thảo để khoảng trống dài `Số:              /QĐ-TCS3`, tuyệt đối không dùng mã tạm DU_THAO-TRINH-KY; (4) Sau khi QĐKT/QĐGS đã ban hành chính thức thì không cập nhật lại số/ngày; (5) Khoảng cách chữ ký trong ô mặc định 5 dòng trống, nếu rớt trang tự động giảm 4 dòng (chuẩn NĐ 30); (6) BBXN Trưởng đoàn đánh số TT 1 và 2, có chênh lệch ghi dòng tiêu đề Giải trình rồi xuống dòng `*/`, không chênh lệch ghi `*/ Không chênh lệch`.
- [2026-11-12] Thống nhất vận hành sổ theo dõi và luồng hồ sơ đi: (1) Tác nghiệp duy nhất trên file macro `Danh sach kiem tra quyet toan pro.xlsm`, giữ nguyên file gốc `Danh sach kiem tra quyet toan.xlsx` để tham chiếu, cấm tạo file bak trong thư mục sổ; (2) Khi tạo bộ hồ sơ đi trình ký hoặc chuyển sang `01_DA_BAN_HANH` (trạng thái `1. Đã ban hành`), tự động di chuyển thư mục công ty sang thư mục `1. TD`, không hỏi lại người dùng.
- [2026-11-13] Thống nhất mô hình Hybrid 2 tầng và chuẩn hóa phôi MAUTONG HOP: (1) Tầng 1 Mail Merge kết nối trực tiếp từ sheet 01_DA_BAN_HANH qua Dòng 1 ẩn (58 trường chuẩn hóa không dấu) và 6 cột công thức chữ =DocSo(...) từ cột 53 đến 58 (BA đến BF), xóa bỏ hoàn toàn sheet đệm DuLieuMerge; (2) Phôi MAUTONG HOP.docx xử lý dứt điểm 20 vị trí Số QĐKT (sửa Ke_toan_truong thành So_QDKT), sửa switch ngày tháng độc lập dd/MM/yyyy chống đảo/lặp, tách khung 2 dòng cho Trưởng đoàn (1. QLDN, 2. Bán hàng) và xóa các hàng trống thừa loại bỏ hiện tượng gạch chân 2 lần ở tiêu đề theo NĐ 30; (3) Tầng 2 bắt buộc chạy dien-bien-ban-tu-bang-tinh để đổ ma trận số liệu nhiều năm từ DTCHEP vào BBXN, BBKT và Mục III NSNN, xóa sạch 100% số liệu mẫu cũ.
- [2026-11-25] Chốt MAUTONG HOP.docx là phôi mặc định cho mọi hồ sơ đi/biên bản/hồ sơ về (không riêng vụ kế hoạch); các vị trí hardcode năm 2026 còn lại trong đoạn biên bản giao nhận hồ sơ giữ nguyên theo yêu cầu người dùng, năm ban hành QĐKT/QĐGS trên dòng ký hiệu số luôn để trống. Xác nhận mô hình Mail Merge (MAUTONG HOP GIAI THE.docx, 197 MERGEFIELD, liên kết đúng 01_DA_BAN_HANH$ trên G:) đã đồng bộ giống hệt (md5 khớp) sang brain "Kiểm tra giải thể", không cần copy lại.
- [2026-11-25] Vụ T&T Biên Hòa: chốt quy tắc kỹ thuật Mail Merge (cột ngày sổ là ngày thật dd/mm/yyyy, cột tiền #.##0, bỏ switch \@ và \#, tên trường không dấu, ánh xạ ngày theo văn bản, Mục III từ sheet QHNS, thêm công văn cam kết doanh thu chi phí tiền lương). Cần áp dụng ngay từ đầu để khỏi sửa lại.

- [2026-11-25] Chốt quy tắc ngày/năm: dự thảo quyết định chưa có số thì bỏ trống cả số và dòng địa danh; mọi trường hợp khác điền đầy đủ theo sổ. Thay thế các câu cũ 'để trống năm' ở giấy giao quyết định và 'năm ban hành luôn để trống'.
- [2026-12-06] Vụ Phát Hoàng Long dựng từ phôi VPT nên hồ sơ về sai người ký (Phạm Đồng Xuân), sai QĐ giao quyền, thiếu ô ý kiến lãnh đạo; cam kết dùng ngành nghề đăng ký và "Kính gửi: Phường...". Chốt: phần hành chính luôn theo MAUTONG HOP; mục "Hồ sơ về"; cam kết ngành nghề theo mặt hàng bán ra, Kính gửi Thuế cơ sở 3; BBKT cỡ 13 toàn bộ.
- [2026-11-25] Cảnh báo bắt buộc: nếu Bảng tính (KQKDSXKD/DTCHEP) có cả dòng chi phí quản lý doanh nghiệp và chi phí bán hàng với số liệu khác 0 nhưng sổ phân công ghi `Chi phí quản lý kinh doanh` (một nội dung gộp), phải báo user trước khi đổ số: nêu số hai dòng, tổng và hỏi gộp một dòng hay tách hai dòng. Xem mục Cảnh báo.
- [2026-12-06] User chốt: phôi MAUTONG HOP đổi 7935 + 2 dòng ý kiến tờ trình XPHC; mẫu cam kết bỏ câu mô tả hàng hóa, ngành nghề để chấm điền theo vụ; bảng BBXN cỡ 13; BBXN dùng Ông/Bà; chức vụ đoàn là trường trộn; QĐ XPHC giữ câu "20% trên số thuế truy thu".
- [2026-12-06] Vụ Thành Sen & chuẩn hóa phôi gốc `MAUTONG HOP.docx` / `MAUTONG HOP GIAI THE.docx`: (1) Biên bản công khai và bàn giao dự thảo biên bản kiểm tra (Mẫu 15/KTT) chốt dùng `Ngay_ket_thuc` (16 giờ 30, cùng ngày kết thúc kiểm tra, bỏ `Ngay_ky_BBKT` cũ trên phôi); (2) Xóa 5 nét vẽ VML lặp đường kẻ thứ 2 dưới Quốc ngữ / cơ quan ban hành trên phôi (chỉ xóa nét lặp, giữ nguyên đường kẻ căn giữa dưới trích yếu); (3) Gỡ sạch toàn bộ switch `\# "#,##0"` và `\@ "dd/MM/yyyy"` trên phôi, đổi 4 tiêu đề ngày tách sang trường cột phụ `Ngay_bao_cao_dd/_MM/_yyyy`, `Ngay_QDKT_dd/_MM/_yyyy` (64 cột trên `01_DA_BAN_HANH$`); (4) Sửa dứt điểm 2 ô `Ke_toan_truong` sót trong Bảng tiến trình kiểm tra (dòng 1) và Bảng danh mục pháp lý (dòng 08) thành `So_QDKT`; (5) Chuyển trang "Quyết định đã giao trực tiếp..." lên trước trang Tờ trình ban hành QĐ XPHC.

## Quy ước nhật ký và văn bản đề nghị ý kiến pháp lý
- Mẫu Nhật ký thanh tra kiểm tra, mục 4 (Tiến hành kiểm tra): cột ngày là trường trộn `Ngay_cong_bo`, không gõ ngày cứng.
- Văn bản đề nghị tham gia ý kiến pháp lý, mục 08 (Quyết định kiểm tra): cột số văn bản là `So_QDKT`, không dùng `Ke_toan_truong`.

## Chốt 11/12/2026: tiêu đề QĐXPHC và tên trường trộn
- Tiêu đề quyết định xử phạt ghi "Về việc xử phạt vi phạm hành chính" (không có "về thuế").
- Mọi trường trộn trong TONG HOP (kể cả phần xác minh, cam kết nối thêm) phải trùng tên cột sheet `01_DA_BAN_HANH`. Tên lạ (`TĐ`, `TV`, `GĐ`, `QĐKT`, `Tên_công_ty`, `Địa_chỉ`, `Thời_kỳ_kiểm_tra`, `Ngày_QĐ`, `NNKD`) làm Word bật hộp hỏi giá trị: đổi sang `Truong_doan`, `Thanh_vien`, `Giam_doc`, `So_QDKT` + `Ngay_QDKT`, `Ten_NNT`, `Dia_chi`; trường rỗng thì bỏ.
- Sau khi nối thêm khối từ phôi khác, quét lại tên trường trước khi báo xong.

## Chốt 22/12/2026: tờ trình ban hành QĐ kiểm tra (DI-02)
- Phôi `templates/MAUTONG HOP.docx` bản 21/12/2026 có **8 căn cứ**; chi tiết và thứ tự xem `references/mau-ho-so-di-ke-hoach.md` mục 1. Vụ lập trước ngày đó chỉ có 4 căn cứ, phải bổ sung đủ khi rà lại.
- Căn cứ QĐ 4342/QĐ-DON (điều chỉnh, bổ sung kế hoạch) đặt ngay sau QĐ 1412/QĐ-DON, không để lẫn xuống dưới Luật Quản lý thuế.
- Thân tờ trình chuẩn 13pt Times New Roman; đổi "Ý kiến của lãnh đạo Đội thuế" thành "Ý kiến của lãnh đạo Tổ Kiểm tra"; khối Cán bộ đề xuất 4 dòng trống; ngắt trang trước khối Tổ Kiểm tra để không còn chữ ký mồ côi.
- Đo phân trang bằng Word COM trên file có mail merge sẽ **treo** vì Word bật hộp thoại SQL ẩn: phải tạo bản sao đã gỡ `<w:mailMerge>` và `word/_rels/settings.xml.rels` rồi mới mở để đo (script `scratch/vina-totrinh/strip_mm.py`). Word đếm paragraph lệch +5 so với python-docx do tính cả paragraph trong header bảng.
- Sau khi sửa phải kiểm lại: còn `mailMerge`, đúng `activeRecord`, số bảng và số MERGEFIELD không đổi.

## Chốt 22/12/2026: tờ trình ban hành QĐ xử phạt VPHC
- Trích yếu: "Về việc: ban hành Quyết định xử phạt vi phạm hành chính." (bỏ "trong lĩnh vực thuế", chữ "định" không viết hoa).
- Nội dung công việc: "Ban hành Quyết định xử phạt vi phạm hành chính đối với «Ten_NNT», MST: «MST» theo kiến nghị tại Biên bản kiểm tra ngày «Ngay_ky_BBKT» của Đoàn kiểm tra theo quyết định số «So_QDKT» ngày «Ngay_QDKT»."
- Căn cứ pháp lý để giải quyết: tách thành **tiêu đề + 7 căn cứ riêng dòng** (Luật XLVPHC 15/2012/QH13 sửa đổi bởi 67/2020/QH14 các Điều 57, 68, 70, 78, 85; Luật QLT 108/2025/QH15; NĐ 125/2020/NĐ-CP ngày 19/10/2020 và NĐ 310/2025/NĐ-CP ngày 02/12/2025; NĐ 118/2021/NĐ-CP; QĐ 1377/QĐ-CT ngày 30/06/2025; QĐ 7935/QĐ-TCS3 ngày 01/12/2026 giao quyền xử phạt; Biên bản kiểm tra thuế đã ký). **Không gộp 1 đoạn** và không ghi sai thành "125/2022/NĐ-CP ngày 19/10/2022".
- "Ý kiến tham gia của các đơn vị liên quan: Không." (không để dòng chấm).
- Đề xuất của cán bộ giải quyết phải có **tổng số tiền kiến nghị** qua trường «Tong_phat_sinh»: "... ban hành Quyết định xử phạt vi phạm hành chính đối với «Ten_NNT». Tổng số tiền kiến nghị (truy thu, phạt và chậm nộp): «Tong_phat_sinh» đồng (chi tiết tại dự thảo Quyết định kèm theo)."
- Ba dòng địa danh của tờ trình ghi "Trấn Biên, ngày ..... tháng ..... năm" (bỏ năm 2026 cố định). Riêng ô ngày tháng của Văn bản đề nghị tham gia ý kiến pháp lý giữ "năm 2026" đúng như phôi.
- Thân tờ trình 13pt Times New Roman. Bố cục đạt: trang 1 từ tiêu đề đến hết khối Tổ trưởng, trang 2 trọn khối Ý kiến phê duyệt, không có chữ ký mồ côi.

## Bài học 22/12/2026: sửa đoạn có MERGEFIELD trong TONG HOP
- **Không** dùng kiểu "ghi đè run đầu, xóa các run còn lại" cho đoạn có trường trộn: cách đó phá cấu trúc field, số MERGEFIELD tụt (lần này mất 6 trường ở 2 đoạn) và văn bản hết tự cập nhật theo sổ.
- Cách đúng: **deepcopy nguyên đoạn từ phôi** (đoạn còn đủ field), chèn vào rồi **ghi lại phần kết quả cache** của từng field theo giá trị thật, lấy từ sổ `01_DA_BAN_HANH` (script `scratch/vina-totrinh/restore_fields.py`).
- Luôn so số MERGEFIELD trước/sau khi sửa. Tăng là do thêm trường mới (ví dụ thêm «Tong_phat_sinh» vào đề xuất), giảm là dấu hiệu hỏng field.
- Tìm đoạn trong docx bằng chuỗi tiếng Việt có thể trượt do khác chuẩn hóa Unicode (NFC/NFD): nên tìm bằng mẩu chữ ASCII (ví dụ `MST: 3602373999`, `THAM GIA`).

