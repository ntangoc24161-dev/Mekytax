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
