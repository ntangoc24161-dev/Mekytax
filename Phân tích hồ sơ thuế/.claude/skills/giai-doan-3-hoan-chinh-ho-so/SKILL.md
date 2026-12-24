---
name: Giai đoạn 3 - Hoàn chỉnh hồ sơ & Sổ sách DN
description: "Hoàn chỉnh hồ sơ khi có sổ sách DN: 23 quy tắc GĐ3, 28 tiêu chí, KQ3 và bản gửi NNT (KQ3_Gui_NNT_Giai_trinh)."
group: Tài chính
updated: '2026-12-15'
---

# Giai đoạn 3 – Hoàn chỉnh hồ sơ khi có sổ sách doanh nghiệp

Thực hiện phân tích toàn diện chuyên sâu khi Người nộp thuế (NNT) đã cung cấp sổ kế toán, sổ kho, giá thành, sổ chi tiết tiền mặt, sao kê ngân hàng và sổ chi tiết TK 511/632 (hồ sơ đạt mức C, D hoặc E). Chạy 23 quy tắc rủi ro chuyên sâu của Giai đoạn 3, rà soát nâng các quy tắc Giai đoạn 2 từ "Sơ bộ" lên "Chắc chắn" (hoặc giải tỏa rủi ro), dựng chuỗi bằng chứng 5 mắt xích cho các giao dịch trọng điểm, tổng hợp Master 28 tiêu chí chuẩn 7 cột và lập Đề cương kiểm tra tại trụ sở NNT phân nhánh xử lý theo thẩm quyền.

> Áp dụng nghiêm ngặt **Khối Q** (Quy tắc chung): Khi có cả bản CQT và bản DN thì bản CQT là chuẩn so sánh; chênh lệch là phát hiện nhóm DQ; ứng dụng không tự ý gán nhãn "Trốn thuế" (cán bộ tự chọn tại cột Nhánh xử lý); kiểm lại độc lập 10 phát hiện điểm cao nhất từ dữ liệu gốc trước khi xuất báo cáo.

---

## Khi nào kích hoạt

- Đã có kết quả Giai đoạn 2 (`KQ2_<MST>_<KY>_v<n>.xlsx`), NNT vừa bàn giao bổ sung sổ sách kế toán.
- Hồ sơ kiểm tra đã đạt mức **C** (có sổ kế toán tổng hợp, 511/632), mức **D** (có thêm kho, giá thành) hoặc mức **E** (có thêm chi tiền mặt, sao kê ngân hàng).
- Các câu lệnh/yêu cầu: "phân tích giai đoạn 3", "chạy lệnh 3", "chạy hoàn chỉnh hồ sơ", "lập bản gửi NNT", "KQ3_Gui_NNT_Giai_trinh", "đối chiếu sổ kế toán với tờ khai", "dựng chuỗi bằng chứng", "tái lập Master 28 tiêu chí", "lập đề cương kiểm tra", "lệnh P3".

---

## Đầu vào

Bên cạnh dữ liệu CQT đã chuẩn hóa ở GĐ2 (IN01–IN07, IN12), tiếp nhận và chuẩn hóa các nguồn DN:
1. **IN08_So_KeToan**: Sổ Nhật ký chung, Sổ Cái TK 111, 112, 131, 133, 152, 154, 155, 156, 331, 3388, 511, 632, 641, 642.
2. **IN09_Kho_GiaThanh**: Sổ Nhập–Xuất–Tồn kho (TK 152/155/156), Bảng tính giá thành đơn vị, Bảng định mức tiêu hao kỹ thuật.
3. **IN10_Chi_tien_mat**: Sổ chi tiết tiền mặt TK 1111 (chi tiết từng phiếu chi).
4. **IN11_Sao_ke_NH**: Dữ liệu sao kê ngân hàng chi tiết (Excel/dòng trích xuất) và danh mục Ủy nhiệm chi.
5. **IN13_So_511_632**: Sổ chi tiết phát sinh Có TK 511 và phát sinh Nợ TK 632 theo từng dòng bút toán (đầu vào của tool đối chiếu 511–632).

---

## Quy trình thực hiện

1. **Kiểm kê lại phần mới nộp:** Tự động gọi lại P1 cho các file mới nhận, cập nhật bảng manifest IN00 và nâng mức hồ sơ từ A/B lên C/D/E.
2. **Chuẩn hóa và đối chiếu CQT vs DN:**
   - So sánh BCTC và tờ khai do DN gửi với bản đã nộp trên cổng CQT. Nếu có sai lệch số liệu, lập phát hiện nhóm `DQ07` (không tự ý bỏ bản nào).
   - Chuẩn hóa các sổ kế toán vào IN08–IN11 và IN13.
3. **Chạy 23 quy tắc chuyên sâu Giai đoạn 3:**
   - Lọc theo loại hình doanh nghiệp (`00_Huong_dan`): Nếu là DN Thương mại thì bỏ qua `KH03`, `KH05`, `LD05` (ghi nhận `KHÔNG_ÁP_DỤNG`); nếu là DN Sản xuất thì áp dụng đầy đủ.
   - Nguồn nào còn thiếu thì quy tắc tương ứng ghi `KHÔNG_ĐỦ_DỮ_LIỆU`, không dừng toàn bộ giai đoạn.
4. **Nâng cấp kết luận quy tắc GĐ2:**
   - Các quy tắc ở GĐ2 mang nhãn "Sơ bộ" (như `TN01`, `TN03`, `TN05`–`TN14`, `TT01`): đối chiếu với sổ kế toán thực tế để:
     - Nâng lên kết luận **"Chắc chắn"** nếu phát hiện sai phạm thực sự.
     - Hoặc **"Giải tỏa"** rủi ro nếu DN giải trình và chứng minh được bằng hạch toán hợp lý (ví dụ: giải tỏa TC3 bằng Sổ XNT kho khớp đúng [141] theo B01-DN hoặc ct140 theo B01-DNN - Quyết định K6).
   - Ghi nhận chi tiết vào sheet `KQ3_Thay_doi_so_voi_GD2`.
5. **Dựng Chuỗi bằng chứng 5 mắt xích (cho các NCC/HĐ trọng điểm - Quyết định K11):**
   - Mắt xích 1: Hóa đơn điện tử hợp pháp (trạng thái CQT, không bị hủy/thay thế).
   - Mắt xích 2: Hợp đồng kinh tế / Đơn đặt hàng / Báo giá / Biên bản nghiệm thu giao nhận.
   - Mắt xích 3: Chứng từ thanh toán ngân hàng (Ủy nhiệm chi, Giấy báo Nợ khớp số tiền và tài khoản đăng ký).
   - Mắt xích 4: Chứng từ nhập kho thực tế (Phiếu nhập kho, thẻ kho, sổ chi tiết NVL/hàng hóa).
   - Mắt xích 5: Sử dụng / Xuất bán thực tế (Phiếu xuất kho sản xuất, bảng phân bổ, hợp đồng bán ra).
   - **Quy tắc K11:** Thiếu chứng từ công ty cung cấp (sao kê, UNC, hợp đồng) không phải là phát hiện vi phạm. Mắt xích thiếu nguồn ghi nhận là **"Không đủ dữ liệu"** (không ghi "Không").
6. **Tổng hợp Master 28 tiêu chí rủi ro (7 cột chuẩn - Quyết định K3):**
   - Lấy kết quả từ BM05 tổng hợp thành sheet `KQ3_Master_28TC` theo đúng 7 cột chuẩn: `ID`, `Tên tiêu chí`, `Phân loại`, `Ngưỡng rủi ro`, `Kết quả phân tích trên hồ sơ`, `Mức độ rủi ro`, `Kiến nghị kiểm tra`.
   - **Quyết định K3:** Nếu không tìm thấy file mẫu Master 8 sheet thì bỏ qua: **chỉ dựng sheet 28 tiêu chí (sheet 08)**, không tự dựng 7 sheet còn lại và không báo như lỗi.
7. **Đối chiếu Doanh thu 511 vs Giá vốn 632 (Quyết định K4):**
   - Thực hiện theo logic và cấu trúc cột của skill `doi-chieu-511-632`. Khóa ghép và cột xuất lấy từ skill, thay thế các khóa giả định.
8. **Lập Đề cương kiểm tra tại trụ sở NNT:**
   - Sắp xếp các nội dung rủi ro theo tổng điểm giảm dần.
   - Cột **Nhánh xử lý**: để trống cho cán bộ lựa chọn (`1. Sai sót thủ tục`, `2. Khai sai dẫn đến thiếu thuế`, `3. Có dấu hiệu trốn thuế`). Ứng dụng không tự ý gán nhãn vi phạm.
   - Nêu rõ danh mục mẫu chứng từ NNT cần xuất trình và bộ câu hỏi chất vấn.
9. **Tự kiểm tra độc lập (Self-check):**
   - Soát lại 10 phát hiện có điểm cao nhất trực tiếp từ dữ liệu gốc (IN01, IN02, IN08, IN09, IN11, IN13). Đảm bảo không có số 0 giả, tổng khớp chi tiết 100%.

---

## Chi tiết 23 quy tắc Giai đoạn 3

1. **`DQ01`** (Thiếu nguồn dữ liệu đầu vào theo quy định).
2. **`GT06`** (Đối chiếu BKMV vs PS Nợ TK 133 trên NKC theo tháng/năm - BT8/BT9).
3. **`GT16`** (Hóa đơn mua vào đạt ngưỡng thanh toán tiền mặt nhưng không có chứng từ thanh toán ngân hàng).
4. **`TN04`** (Tỷ lệ Giá vốn / Doanh thu thuần cao bất thường - TC28).
5. **`TN17`** (Số dư Nợ phải trả người bán TK 331 lớn bất thường so với quy mô hoạt động).
6. **`TN18`** (Chi phí quản lý doanh nghiệp TK 642 tăng đột biến không tương xứng doanh thu).
7. **`TT02`** (Phiếu chi tiền mặt thanh toán tiền mua hàng vượt ngưỡng P10/P11).
8. **`TT03`** (Chi tiền mặt nhiều lần trong cùng 1 ngày cho cùng 1 NCC có tổng giá trị vượt ngưỡng - BT7).
9. **`TT04`** (Phát sinh vay mượn tiền mặt nội bộ / cá nhân lớn TK 3388, TK 341).
10. **`TT05`** (Công nợ phải thu khách hàng TK 131 tồn đọng lâu năm không thu hồi).
11. **`TT06`** (Nghiệp vụ rút tiền gửi ngân hàng nhập quỹ tiền mặt với giá trị lớn bất thường).
12. **`KH01`** (Sổ kho: Tồn kho âm tại một số thời điểm trong kỳ).
13. **`KH02`** (Hàng tồn kho luân chuyển chậm, ứ đọng kéo dài không trích dự phòng).
14. **`KH03`** (Định mức tiêu hao NVL sản xuất thực tế vượt quá định mức kỹ thuật đã ban hành).
15. **`KH04`** (Đối chiếu Tổng tồn cuối kỳ TK 152+155+156 với Chỉ tiêu [141]/[140] trên BCTC).
16. **`KH05`** (Cơ cấu chi phí 621, 622, 627 bất thường trong giá thành sản phẩm).
17. **`KH06`** (Nghiệp vụ xuất kho bán hàng hoặc điều chuyển không có hóa đơn chứng từ kèm theo).
18. **`KH07`** (Đối chiếu giá trị xuất kho thành phẩm/hàng hóa với Giá vốn hàng bán TK 632).
19. **`DT01`** (Đối chiếu 511 vs 632: Bán dưới giá vốn, lợi nhuận gộp âm từng dòng bút toán).
20. **`DT02`** (Đối chiếu 511 vs 632: Dòng ghi nhận Doanh thu 511 nhưng không có Giá vốn 632).
21. **`DT03`** (Đối chiếu 511 vs 632: Dòng ghi nhận Giá vốn 632 nhưng không có Doanh thu 511).
22. **`LD02`** (Lệch giữa Chi phí lương trên BCTC [TK 641, 642, 622] với TNCT trên QTT TNCN - TC23).
23. **`LD05`** (Chi phí nhân công trực tiếp vượt mức tương quan với doanh thu sản xuất).

Sau `LD02`, nếu loại hình DNTN hoặc TNHH MTV cá nhân: nạp skill `loai-luong-chu-dntn-tnhh-mtv` (Bước 4b). Dùng bảng lương/HĐLĐ/BHXH ở `2.4` để khép Case A2/B2 (GĐ thuê) và cộng BHXH/phụ cấp Case A1/B1 khi tách được. Không trừ 642 Số kiểm tra khi cán bộ chưa chốt.

---

## Hợp đồng đầu ra

Xuất file Excel kết quả tích lũy **chỉ chứa các giá trị tĩnh**:
`KQ3_<MST>_<KY>_v<n>.xlsx` (mẫu chuẩn tại `KQ3_MAU_Hoan_chinh_ho_so.xlsx`) gồm 9 sheet:
1. **`KQ3_Phat_hien_tong`**: Tổng hợp cả 80 quy tắc rủi ro, mỗi quy tắc có 1 trạng thái chuẩn.
2. **`KQ3_511_632`**: Kết quả đối chiếu chi tiết 511 vs 632 (lãi gộp, bán dưới giá, dòng không khớp).
3. **`KQ3_Kho_Gia_thanh`**: Bảng phân tích nhập xuất tồn kho và giá thành định mức.
4. **`KQ3_Cong_no_Tien_mat`**: Kết quả rà soát công nợ 131/331, quét chi tiền mặt 111 và sao kê ngân hàng 112.
5. **`KQ3_Chuoi_bang_chung`**: Bảng đánh giá 5 mắt xích cho các NCC và hóa đơn trọng điểm.
6. **`KQ3_Master_28TC`**: Bảng Master 28 tiêu chí rủi ro đủ 7 cột chuẩn.
7. **`KQ3_De_cuong`**: Đề cương kiểm tra tại trụ sở NNT xếp theo điểm, có cột nhánh xử lý.
8. **`KQ3_Thay_doi_so_voi_GD2`**: Bảng theo dõi các quy tắc đổi trạng thái, nâng thành chắc, hoặc giải tỏa so với GĐ2.
9. **`KQ3_Con_thieu`**: Bảng tổng hợp các nội dung DN vẫn chưa cung cấp và kiến nghị xử lý.

---

## Câu lệnh thực thi mẫu

### Lệnh đầy đủ (P3):
```text
Giai đoạn 3 – Hoàn chỉnh hồ sơ <FOLDER>, MST <MST>, kỳ <KY>. Áp dụng khối Q. Đã có kết quả giai đoạn 2 (KQ2 v<n>), công ty vừa gửi sổ sách.
1. Chạy P1 lại cho phần mới nhận, cập nhật mức hồ sơ.
2. Chuẩn hóa nguồn công ty vào IN08–IN11, IN13 (và IN04, IN03 nếu công ty gửi bản riêng). So từng nguồn công ty với bản cơ quan thuế; chênh lệch ghi thành phát hiện DQ.
3. Chạy 23 quy tắc giai đoạn 3 cho nguồn đã có. Nguồn còn thiếu thì quy tắc ghi KHÔNG_ĐỦ_DỮ_LIỆU, không dừng cả giai đoạn. Chọn nhánh thương mại hay sản xuất theo loại hình: <LOẠI HÌNH>.
4. Chạy lại các quy tắc giai đoạn 2 đang ở nhãn "sơ bộ" mà nay có sổ; nâng thành "chắc" hoặc đổi kết luận, ghi rõ khác gì so với KQ2.
5. Dựng chuỗi bằng chứng 5 mắt xích (hóa đơn, hợp đồng/đơn hàng, thanh toán, nhập kho, sử dụng) cho NCC và HĐ trọng điểm; chấm điểm và ước tính tác động thuế.
6. Lập Master 28 tiêu chí, đề cương xếp theo điểm, danh mục nội dung còn thiếu.
7. Kiểm lại độc lập 10 phát hiện điểm cao nhất từ dữ liệu gốc.
Đầu ra: KQ3_<MST>_<KY>_v1.xlsx theo hợp đồng đầu ra mục 4, có KQ3_Thay_doi_so_voi_GD2 và KQ3_Con_thieu.
```

### Lệnh siêu ngắn:
```text
Hoàn chỉnh GĐ3 hồ sơ <FOLDER> MST <MST> kỳ <KY> loại hình <LOẠI HÌNH> xuất KQ3 và bản gửi NNT
```

## Nguyên tắc dùng chung
Đọc `skills/phan-tich-ho-so-thue/so-nguyen-tac.md`. Tệp giải trình theo `skills/phan-tich-ho-so-thue/references/bieu-mau-bo-sung.md`. Trước khi giao: cổng kiểm `kiem-tra-cong-ho-so` và kiểm lại 10 phát hiện điểm cao (Q12).

## Khấu hao và thuế suất khi có sổ (TN20)
Có sổ TSCĐ, sổ công cụ dụng cụ: chạy `skills/khau-hao-tscđ/scripts/kiem_khau_hao.py` từng năm, kèm `--tk214` từ sổ cái. KH01 đến KH07 là điểm cần xem của TN20, không tự đổi mức hay cộng số tiền truy thu. Đối chiếu chỉ tiêu B4 tờ khai trước khi nêu phần không được trừ.
Khi có phát sinh thu nhập tính thuế tăng thêm: xác định thuế suất và giảm thuế theo skill `giam-thue-tndn`.

## Đầu ra thêm của Lệnh 3 (N09, N10)
Thuộc cùng Lệnh 3, chạy ngay sau `lap_kq3.py`. Không chờ cán bộ hỏi "lập bản gửi NNT".
1. Sheet `Boc_tach_TNDN` và `Boc_tach_Cau_thanh` trong KQ3 kết luận (ghi vào đúng tệp KQ3 vừa lập, sao lưu `_sao_luu/<timestamp>` trước).
2. Bản gửi công ty `KQ3_Gui_NNT_Giai_trinh_<MST>_<kỳ>.xlsx` (tệp riêng), kiểm bằng `kiem_ban_gui.py`. Ghi `tep_ket_qua.kq3_ban_gui`. Tệp giải trình 10 sheet chỉ dùng nội bộ, không gửi NNT.
Cách làm, ba mức, lỗi cần tránh (B1 đến B8): `skills/phan-tich-ho-so-thue/references/boc-tach-tndn-va-ban-gui-nnt.md`. Số tham gia là dự kiến để yêu cầu giải trình, không phải số truy thu.

## Chạy bằng script (đọc tệp cấu hình)

Lệnh 3 gồm KQ3 nội bộ rồi bản gửi công ty, chạy liền. Chat "chạy lệnh 3" chạy đủ ba lệnh dưới. Không gọi `chay_ho_so.py` khi chỉ chạy Lệnh 3 (script đó chạy lại cả KQ1-KQ3).

1. `python skills/giai-doan-3-hoan-chinh-ho-so/scripts/lap_kq3.py <cau_hinh_ho_so.json> --ver v1`

Cần đã có KQ1.3, KQ2.1, KQ2.2. Lập KQ3 kết luận (80 quy tắc, 28 tiêu chí), danh sách dấu hiệu, tệp giải trình 10 sheet; không ghi đè.
Giới hạn: ánh xạ BCTC Thông tư 133 và Thông tư 200 (`doi_tt200` đổi mã B01-DN, B02-DN sang mã 133; TN07, TN08 chỉ chạy với TT200); đã chạy hồ sơ thương mại 2 năm và sản xuất 6 năm; quý không đủ HĐĐT thì không so; năm không có sổ nhật ký chung thì các phép kiểm dựa trên sổ (GT06, TN18, TT03, DT01-DT03) chỉ xét năm có sổ, không có năm nào thì KHÔNG_ĐỦ_DỮ_LIỆU; test mới phủ phần ánh xạ (`test_quy_tac.py`); chưa lập chuỗi bằng chứng 5 mắt xích và đề cương riêng (cột trong KQ3 để cán bộ điền).

2. `python skills/phan-tich-ho-so-thue/scripts/bo_dung/chay.py <cau_hinh_ho_so.json> --thu <thư mục thử>` rồi, nếu số ổn, chạy lại không có `--thu`. Thêm `Boc_tach_TNDN`, `Boc_tach_Cau_thanh` vào KQ3 kết luận; lập `KQ3_Gui_NNT_Giai_trinh_<MST>_<kỳ>.xlsx`; ghi `tep_ket_qua.kq3_ban_gui`. Mở Excel tính lại và lưu.

3. `python skills/phan-tich-ho-so-thue/scripts/kiem_ban_gui.py <bản gửi>`. Nếu còn sheet rời: `python skills/giai-doan-3-hoan-chinh-ho-so/scripts/gop_sheet_ban_gui.py <cau_hinh_ho_so.json> --ver vN`.

Trước khi giao cả bộ: `skills/kiem-tra-cong-ho-so/scripts/kiem_doc_lap.py <cau_hinh_ho_so.json>` (Q12). Đó là bước kiểm độc lập, không gộp vào Lệnh 3.

## Bổ sung phát hiện sau khi đã giao (tô đỏ)
Khi cán bộ yêu cầu thêm một phát hiện vào bộ đã giao mà không dựng lại: làm trên bản sao, tô đỏ để phân biệt, đổi `--ver`.
- Ghi nhập kho trước ngày lập hóa đơn: `python skills/giai-doan-3-hoan-chinh-ho-so/scripts/bo_sung_nhap_truoc.py <cau_hinh_ho_so.json> --gui <bản gửi hiện hành.xlsx> --ver v2`. Thêm sheet đỏ BS01 vào KQ3 kết luận, dòng đỏ vào danh sách dấu hiệu và câu hỏi đỏ vào bản gửi. Chỉ đọc sổ chi tiết TK 156 (doanh nghiệp thương mại); sản xuất nhập TK 152 thì chưa dùng được.
- Công ty nộp lại tờ khai, BCTC (BS02): `python skills/giai-doan-3-hoan-chinh-ho-so/scripts/bo_sung_nop_lai.py <cau_hinh_ho_so.json> --gui <bản gửi hiện hành.xlsx> --ver v6 --ver-gui v2 [--moc YYYY-MM-DD]`. Thêm sheet đỏ Nop_lai_to_khai (lần đầu so lần cuối, chỉ tiêu chính), dòng BS02 vào KQ3, dòng đỏ vào dấu hiệu, câu hỏi đỏ và sheet G_Nop_lai_to_khai vào bản gửi. Năm nào chênh giá vốn sổ so BCTC (DT03) bằng đúng phần điều chỉnh khi nộp lại BCTC thì ghi chú đỏ vào DT03. Số tiền là thuế công ty tự điều chỉnh tăng (thuần), không cộng với quy tắc khác. Cổng C10 không đếm dòng BS vào 80 quy tắc.
- Hàng tồn lâu chưa xuất: skill `phan-tich-xnt-kho`, `ton_kho_lau.py --ghi` thêm sheet KQ2_Kiem_tra_ton_kho vào KQ2.2.
- Tệp người lập đã đổi tên (ví dụ bỏ tiền tố `KQ3_`): giữ tên đó, sửa trên bản sao, không dựng đè.

## Bản gửi công ty: quy tắc cố định (chốt 11/12/2026)

- Lệnh 3 lập bản gửi bằng `bo_dung/chay.py` (thử rồi ghi), không bằng `chay_ho_so.py`. `chay_ho_so.py` chỉ khi cán bộ bảo chạy lại cả hồ sơ.
- Bản gửi chỉ gồm Huong_dan, Danh_muc_cau_hoi và các sheet nội dung A-F. Câu mới phải vào đúng sheet nội dung (`gop_sheet_ban_gui.py` lo việc này), không để sheet rời.
- Người bán bất thường: F0 (tô đỏ), không hoạt động tại địa chỉ, ngừng chưa hoàn thành thủ tục, tạm ngừng; liệt kê từng hóa đơn.
- Câu ghi thẳng 154, 632 chỉ lấy khoản từ 20 triệu (`boc_tach.nguong_ghi_thang`).
- Chạy `doi_chieu_cau_hoi.py`, báo cán bộ mọi dòng BỎ QUA.
- Số chênh lệch âm ghi bằng chữ "giảm" kèm số dương.
- HD01 tính cả người bán F0 chỉ có trên bảng kê.
- Có bảng lương tháng trong thư mục 2.4 thì bản gửi tự thêm các câu P1-P7 (so quyết toán TNCN, so TK 334, chi tiền mặt, ngày công và làm thêm, khoản miễn, bảo hiểm, bảng lương thiếu hoặc trùng); phân tích nội bộ bằng `phan_tich_bang_luong.py`.

## Phân tích bảng lương các năm (chốt 11/12/2026)

Lệnh chạy chung đã gồm bước này. Chạy riêng: `python skills/giai-doan-3-hoan-chinh-ho-so/scripts/phan_tich_bang_luong.py <cau_hinh_ho_so.json> [--thu-muc "..."]`.

1. Nguồn: tệp `BANG LUONG-T<m>.<năm>.xlsx` trong thư mục 2.4 (sheet `LCT`, `BCC`), tệp theo dõi đóng bảo hiểm. Tệp chép trùng ở thư mục con chỉ đọc một lần; hai tệp khác nội dung cho cùng tháng thì báo.
2. Mẫu bảng lương: bộ đọc lấy cột theo vị trí quanh cột "Tổng thu nhập" của mẫu Nhất Vinh. Công ty khác phải so tổng đọc được với dòng cộng trên tệp trước khi dùng; không đọc được thì báo, không coi là không có lương.
3. Đối chiếu: sổ TK 334 theo tháng và năm, chi tiền mặt và ngân hàng, quyết toán TNCN theo từng người (so theo họ tên), danh sách đóng bảo hiểm.
4. Điểm cần xem: thiếu tháng hoặc năm, hai tháng giống hệt nhau, ngày công vượt chuẩn hoặc khác chấm công, làm thêm quá trần, lương dưới tối thiểu vùng, người bị trừ bảo hiểm ít hơn số người có lương, khoản ghi miễn.
5. Đầu ra: `Phan_tich_bang_luong_<MST>_<kỳ>.xlsx` là tệp nội bộ; bản gửi chỉ nhận các câu trung tính P1-P7. Năm không có nguồn để trống. Chỉ là điểm cần xác minh, làm thêm giờ không phải căn cứ loại chi phí.
6. Tệp trong thư mục lương nhưng tên người không thuộc công ty (ví dụ `LUONG & PIT`): không đưa vào, báo cán bộ.

## Phiếu chi gộp và số "chưa tách được mục" (chốt 11/12/2026)

- Một phiếu có thể vừa trả lương (334, 338) vừa mua hàng, trả tiền thuê. Phần lương không tính vào tổng và ngưỡng tiền mặt; nhóm "ghi thẳng 154" chỉ cộng đúng dòng Nợ 154, không lấy cả phiếu.
- Trước khi giao, đọc nhóm "Chưa tách được mục" của `Boc_tach_Cau_thanh`: mỗi nhóm trong đó phải giải thích được (thường là hóa đơn chỉ có trên bảng kê). Thấy tài khoản 334, 111 hoặc số lớn bất thường thì coi là lỗi bộ tính.
- Câu bản gửi có số tiền lớn: dò vài dòng xem nội dung có khớp số tiền không.

## Đặc điểm sổ cần xử lý trước khi cộng (chốt 11/12/2026)

- Số phiếu lặp lại giữa các tháng: gắn thêm ngày, nếu không sẽ cộng dồn cả năm vào một phiếu.
- Cột tài khoản đối ứng sai (trùng chính tài khoản): lấy lại từ vế bên kia cùng phiếu.
- Sổ không có số hóa đơn: ghép theo tiền, thuế và ngày.
- Bảng kê của công ty có thể nằm lẫn trong thư mục sổ: xem dòng báo của `do_nguon.py`.
- Một số chứng từ gồm nhiều hóa đơn (tiền điện nhiều tháng): tính đủ theo dòng sổ.

## Sao kê ngân hàng (thêm 23/12/2026)

Khai `nguon.sao_ke` trong cấu hình là mẫu đường dẫn, có thể chứa `{nam}`, ví dụ `2. HO SO NNT CUNG CAP/2.3*/*/LichSuTaiKhoan_{nam}.Q*.xlsx`. Có nguồn này thì `scripts/sao_ke.py` chạy bốn quy tắc: GT16 (thuế đầu vào của hóa đơn đạt ngưỡng chưa thấy chi cùng số tiền), TT02 (hóa đơn không thấy giao dịch nào khớp, cả số tiền và tên người bán), TT04 (đối tác vừa thu vừa chi từ 100 triệu mỗi chiều, khoản hoàn đúng số tiền trong 45 ngày), TT06 (tháng sổ TK 112 lệch sao kê trên 1 triệu, chuyển sang tài khoản khác, năm thiếu sao kê).
- Hóa đơn ngoài kỳ sao kê, sát cuối kỳ (30 ngày), hoặc rơi vào tháng sao kê chưa phủ đủ KHÔNG bị tính là chưa khớp; số lượng được ghi ở cột ghi chú.
- Ghép theo số tiền (hóa đơn, hoặc tổng hóa đơn cùng người bán cùng ngày) trong cửa sổ 30 ngày trước đến 120 ngày sau ngày hóa đơn; mỗi giao dịch chỉ dùng một lần.
- Chỉ là điểm cần xem: thanh toán qua tài khoản khác, bù trừ công nợ hay tiền mặt đều không thấy được trên một sao kê. Phải hỏi công ty đủ tài khoản trước khi kết luận.
- Bố cục sao kê nhận theo tên cột (STT, ngày giờ giao dịch, phát sinh nợ, phát sinh có, số dư, diễn giải). Bố cục khác thì thêm nhánh vào `sao_ke.doc`, kèm test trong `test_sao_ke.py`.

## Bổ sung thủ công vào KQ3 và bản gửi (thêm 23/12/2026)

- Câu hỏi cán bộ soạn kèm bảng số liệu: `scripts/bo_sung_cau_hoi_tay.py <cấu hình> --file <cau_hoi_bo_sung.json> --ver t9`, rồi `gop_sheet_ban_gui.py --ver v9` và `doi_chieu_cau_hoi.py`. Chạy lại cả quy trình thì bản gửi dựng lại không có các câu này, phải chạy lại ba bước trên.
- Vật tư xuất vượt định mức tính ra giá trị, đưa vào bóc tách chi phí loại TNDN: `scripts/bo_sung_vuot_dinh_muc.py <cấu hình> --file <vuot_dinh_muc.json> --ver v9`, rồi mở Excel tính lại và chạy `kiem_doc_lap.py`. Script không tự đọc tệp định mức (mỗi công ty một bố cục): cán bộ nhập định mức và số xuất kho vào JSON. Mức "Cần giải trình", phần vào chi phí theo tỷ lệ kết chuyển TK 154. Bảng định mức phải kiểm trước: nguyên vật liệu mỗi bộ không được nhỏ hơn khối lượng thành phẩm mỗi bộ, và khối lượng thành phẩm lớn hơn khối lượng một loại thép là bình thường vì thành phẩm còn thép tấm, thép góc, thép vằn.

## Công ty vận tải, cho thuê xe
Bản gửi công ty phải có bảng tính đơn giá theo từng xe: khai `"kinh_doanh_van_tai": true` trong cấu hình hồ sơ, hoặc chạy `scripts/them_bang_don_gia_xe.py` (xem mục "Lệnh 3: bóc tách chi phí và bản gửi công ty" của skill `phan-tich-ho-so-thue`).

## Pitfalls
- Chat "chạy lệnh 3" phải chạy luôn `bo_dung/chay.py` (thử rồi ghi) và `kiem_ban_gui.py`. `lap_kq3.py` một mình không lập `KQ3_Gui_NNT_Giai_trinh`.
- Không gọi `chay_ho_so.py` khi chỉ chạy Lệnh 3.
