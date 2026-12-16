# Bố cục sổ đã đọc được

Nhận theo tiêu đề và tên sheet, không theo công ty. Gặp bố cục khác: thêm dòng vào đây sau khi viết bộ đọc và test.

| Nguồn | Bố cục 1 | Bố cục 2 | Hàm |
|---|---|---|---|
| Nhật ký chung | Tiêu đề một dòng: "Ngày hạch toán", "Số chứng từ", "Phát sinh Nợ", "Phát sinh Có" | Hai tầng: "Chứng từ" (Ngày, Số), "Phát sinh" (Nợ, Có); ngày, số chỉ ghi ở dòng đầu bút toán | `nkc.doc_nkc` |
| Bảng kê mua, bán | Sheet tên có "mua" hoặc "bán ra", cột "Số hóa đơn", "Ngày hóa đơn", "Mã số thuế" | Sheet `Vatvao` hoặc `Vatra` kèm sheet phẳng `Bangke` (Số, Ngày, Mst, Tiền, Thuế, dòng "Tổng cộng") | `doc_bang_ke` |
| Sổ cái, sổ tài khoản | Sổ cái tổng hợp, mỗi khối "Tài khoản: NNN - ..." | Mỗi tài khoản một tệp: "Số dư đầu", "Cộng phát sinh", "Số dư cuối" | `doc_so_cai`, `doc_so_chi_tiet` |
| Nhập xuất tồn | "Mã hàng", "Đầu kỳ", "Nhập kho", "Xuất kho", "Cuối kỳ" | "Mã vt", "Đầu kỳ", "Nhập", "Xuất", "Cuối kỳ"; có dòng nhóm và dòng "Tổng cộng" | `doc_ton_kho` |
| Công nợ 131, 331 | Mỗi dòng 9 giá trị có số tài khoản | Cột "Mã đt", tiêu đề hai tầng Nợ, Có; dòng "Tổng cộng" | `doc_cong_no` |
| Sổ chi tiết mua hàng | Có cột "Mã hàng", "Số chứng từ", "Giá trị mua" | Chưa gặp | `doc_so_mua` |

Đã thử trên: một công ty dùng bố cục 1 (xây lắp, Thông tư 200), một công ty dùng bố cục 2 (thương mại, Thông tư 133).

## Bố cục thêm 02/12/2026

| Nguồn | Bố cục | Hàm | Lưu ý |
|---|---|---|---|
| Sổ chi tiết tài khoản | Tiêu đề "Tài khoản: NNN"; cột "Phát sinh Nợ", "Phát sinh Có", "Dư Nợ", "Dư Có"; nhiều trang, vị trí cột đổi giữa trang | `doc_so_chi_tiet` | Bản in có thể mất dòng khi sang trang: dùng dòng "Cộng" và báo LỆCH |
| Công nợ | Sổ chi tiết nhiều đối tượng, khối "Tên khách hàng:", "Tên nhà cung cấp :" | `doc_cong_no` | Trả dạng tổng hợp; đã khớp nhật ký chung |
| Bảng kê | Tệp đã chuẩn hóa, sheet `Bang_ke_Mua_vao`, `Bang_ke_Ban_ra`, cột So_HD, Ngay_HD | `doc_bang_ke` | Bỏ qua các sheet HĐĐT cùng tệp |
| HĐĐT | Một tệp hai sheet "Mua vao", "Ban ra" | `doc_hddt` | Chọn sheet theo tên |
| Tờ khai GTGT | Thư mục lẫn tờ khai TNCN quý cũng có [23], [34] | `doc_to_khai_gtgt` | Chỉ nhận mã tờ khai 01, 842 |


## Bố cục thêm 03/12/2026

| Nguồn | Bố cục | Hàm | Lưu ý |
|---|---|---|---|
| Nhật ký chung | Mẫu S03a-DN: "Ngày tháng ghi sổ", "Chứng từ" (Số hiệu, Ngày tháng), "Số hiệu TK đối ứng", "Số phát sinh" (Nợ, Có). Dòng đầu chứng từ có ngày và tổng; dòng dưới chỉ có tài khoản và tên tài khoản | `nkc._nkc_s03a` | Không có cột đối ứng: gán trong chứng từ (cùng số tiền, không có thì dòng phía kia lớn nhất). Diễn giải lấy của dòng đầu chứng từ |
| Nhập xuất tồn | Mỗi tháng một sheet ("01-24", "02"...), "Mã hàng", "TỒN ĐẦU KỲ", "NHẬP TRONG KỲ", "XUẤT TRONG KỲ", "TỒN CUỐI KỲ" (SL, TT) | `doc_ton_kho` (`_nxt_theo_thang`) | Chỉ lấy sheet đúng năm trong tên tệp; tháng thiếu ghi `NXT_THANG_THIEU`. Đã khớp BCTC [141] 5 năm |
| Công nợ | "BẢNG TỔNG HỢP CÔNG NỢ", "Tài Khoản : [1311 - ...]", cột "Mã Khách hàng", "Dư đầu", "Phát sinh", "Dư cuối" (Nợ, Có) | `doc_cong_no` | Đã khớp BCTC [131], [311], [312] |
| Bảng kê | Mỗi tháng một sheet, tiêu đề đổi giữa tháng; danh sách hóa đơn cổng HĐĐT (sheet VAT RA, VAT VAO); tệp HTKK tháng (PL 01-1, PL 01-2, tiêu đề hai dòng) | `chuan_hoa_bang_ke.py` ra tệp chuẩn hóa rồi `doc_bang_ke` | Bán ra khớp tờ khai [34] từng năm |
| Bảng kê | Tệp quý, sheet `Báo cáo`, dòng 3 tiêu đề, dòng 4 nhãn nhóm HHDV có chữ "chịu thuế GTGT" | `chuan_hoa_bang_ke.py` (không gộp dòng nhóm vào tiêu đề; cột thuế lấy ô ngắn nhất) | Không lấy cột 1 làm thuế |
| Chưa đọc | Tệp xuất FoxPro (cột sh_ctu, ngayctu, tk_no, tk_co, no, co), chữ mã VNI | không | Gặp ở một công ty: chỉ có tháng 12 nên không dùng, đề nghị bổ sung |

## Bố cục thêm 08/12/2026

| Nguồn | Bố cục | Hàm | Lưu ý |
|---|---|---|---|
| Nhật ký chung | S03A-DNN: tiêu đề "Ngày Ghi Sổ" (xuống dòng), "Số hiệu TK ĐƯ", "Phát sinh trong kỳ"; dòng đầu chứng từ có ngày và tổng, dòng dưới có tài khoản | `nkc._nkc_s03a` | Cùng nhánh S03a-DN; nhận theo tiêu đề, không theo công ty |
| Sổ chi tiết tài khoản | S03b-DNN: "Mã hiệu : {tk}", sheet đầu có thể là trang ký (SHN); tiêu đề hai tầng Nợ/Có; dòng Số dư đầu / Cộng phát sinh / Số dư cuối | `doc_so_chi_tiet` (`_so_chi_tiet_s03b`) | Chọn sheet có mã hiệu đúng TK, không lấy sheet đầu nếu trống |
| Công nợ | "SỔ TỔNG HỢP CÔNG NỢ THEO ĐỐI TƯỢNG", cột TT / Mã / Tên đối tượng / Số dư đầu kỳ / Phát sinh / Số dư cuối kỳ | `doc_cong_no` | Không có dòng Tổng cộng thì cộng các đối tượng |
| BCTC XML | Bộ B01b-DNN TT133, `maTKhai` 684; BCTC HTKK cũ `maTKhai` 50 | `xml_tkhai.parse_xml` | 683 (B01a-DNN) và 402 đã có; thiếu 684 thì parse trả None và Lệnh 2 dừng |

## Bố cục thêm 15/12/2026

| Nguồn | Bố cục | Hàm | Lưu ý |
|---|---|---|---|
| Nhật ký chung | Sheet `NKC`, tiêu đề hai dòng: "Tài khoản" (Nợ, Có) + "Thành tiền"; mỗi dòng một cặp đối ứng | `nkc._nkc_tk_no_co_thanh_tien` | Phần mềm SMART; không lấy sheet chữ ký KTCHUKY |
| Nhập xuất tồn | Sheet tổng hợp `TH156`: "Mã"/"hiệu", "Tên VTHH", "Tồn đầu kỳ" / "Nhập trong kỳ" / "Xuất trong kỳ" / "Tồn cuối" (SL, GT) | `doc_ton_kho` (`_nxt_ma_hieu`) | Sheet chi tiết CT156 không dùng để lấy tổng |
| Công nợ | SMART PHAI THU/TRA hai sheet: `CT` "SỔ CHI TIẾT CÔNG NỢ THEO ĐỐI TƯỢNG" rồi `TH` "SỔ TỔNG HỢP CÔNG NỢ THEO ĐỐI TƯỢNG" | `doc_cong_no` | Ưu tiên sheet tên `TH` hoặc tiêu đề "SỔ TỔNG HỢP CÔNG NỢ"; không ghép CT vì CT chiếm rows[:20] |
