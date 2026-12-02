# Sheet và cột bổ sung bắt buộc (N04)

Áp thêm lên mẫu 1.4. Hồ sơ mẫu để đối chiếu: `ket-qua/THANH_SEN_3603403068/` (KQ2 v2, KQ3 v7).

**Tệp mẫu đã có bố cục này** (cập nhật 30/11/2026): KQ2.1, KQ2.2, `KQ3_NNT_Giai_trinh_Chi_tiet.xlsx` trong `thu-muc-mau-ho-so-doanh-nghiep/MAU_FILE_TONG_HOP`. Mẫu chỉ có tiêu đề và công thức; việc điền số cho phần bổ sung vẫn chưa có công cụ dùng chung. `KQ2_NCC_chi_tiet_HD` là sheet chi tiết hóa đơn cũ, giữ để tra, không còn đẩy cờ. `IN07_NCC_CanhBao` giữ dạng danh sách phẳng. Thiếu nguồn thì ghi rõ, không điền 0.

## KQ2.1

| Sheet | Phải có |
|---|---|
| `KQ2_Doi_chieu_GTGT` | Phần II theo từng quý, dòng cộng năm mới có TNDN và BCTC; cột chênh lệch giữa các nguồn như Phần III; cỡ chữ vừa ô |
| `KQ2_NCC_mua_vao` | I. NNT so F0, F1, Công an. II. Tổng hợp (F0, Top-5). III. Mỗi NCC một dòng: MST, tên, số HĐ, mua từng năm, tổng, thuế, tỷ trọng, thuộc F0, số và ngày công văn, số HĐ chỉ ở một nguồn. IV. Trạng thái đăng ký thuế khác "đang hoạt động" và "ngừng đã hoàn thành thủ tục": tổng hợp theo trạng thái (số NCC, mua từng năm, tổng, thuế) và chi tiết MST, tên, mỗi trạng thái hai cột giá trị và thuế, cột tổng |
| `IN07_NCC_CanhBao` | A. NNT (F0, F1, Công an). B. NCC trùng sheet F0 |
| `KQ2_TNCN_LD2` | I. Tổng hợp QTT. II. Thu nhập nhiều nguồn theo người và năm. III. Định danh và lịch sử. IV. Quý so quyết toán. V. Có MST nhưng sai hoặc không thống nhất thông tin. VI. Chưa đăng ký MST tại thời điểm xét. VII. 05-1 không có bảo hiểm, 05-2 không khấu trừ, kèm thu nhập nơi khác |

## KQ2.2

| Sheet | Phải có |
|---|---|
| `KQ2_511_632` | Kẻ bảng, tô tiêu đề, đánh dấu bất thường; I. theo năm; II. chi tiết theo hợp đồng đặt cuối sheet |
| `KQ2_Kho_Gia_thanh` | Phần 3 có cột TK 154; tồn kho sổ = 152 + 154 + 155 |
| `KQ2_NhapKho_HoaDon` (mới) | A. Nhập kho XNT so TK kho và sổ mua. B. Mua vật tư không qua kho. C. Hóa đơn cần xem (không thấy HĐĐT, ghi nhầm số, lệch giá trị, ghi nhập trước ngày HĐ). D. Đơn giá chênh từ 1,5 lần |
| `KQ2_Cong_no_Tien_mat` | Cờ TC20 dùng dư Có gộp TK 331 |
| `KQ2_CongNo_DoiTuong` (mới) | A. Số dư gộp so sổ cái, BCTC công ty, BCTC cơ quan thuế. B. Từng khách hàng 131. C. Từng người bán 331. D. Chi tiền trả khách. E. Người bán trả lại tiền. Có cột dấu hiệu và giải trình |

## Tệp giải trình NNT (10 sheet)

| Sheet | Cột, bảng bổ sung |
|---|---|
| `1_NCC_F0_CanhBao` | Bảng NCC theo trạng thái đăng ký thuế như mục IV ở trên |
| `2_NCC_DKKD_bat_thuong` | Ngày bắt đầu hoạt động, nguồn ngày, ngày đổi trạng thái, tổng thời gian hoạt động (tháng) |
| `3_Ty_le_gia_von` | Hóa đơn ghi nhập kho trước ngày hóa đơn; mua vật tư không qua kho |
| `7_Lech_HDDT_BangKe` | Cột ngày HĐ theo HĐĐT và theo bảng kê; ghi chú hóa đơn không có giá chưa thuế, ghi nhầm số |
| `8_Cong_no_TK131_TK331` | Chi tiền trả khách; người bán hoàn tiền |

## KQ1.3

Sau mỗi lần nạp thêm dữ liệu: cập nhật mức đủ của từng IN, khả năng chạy 80 quy tắc và danh sách đề nghị bổ sung.

## Diễn giải, nhận xét, nội dung cần kiểm tra (KQ2.1, KQ2.2)
Mỗi sheet có khối cuối: A. Diễn giải cách đọc; B. Nhận xét; C. Nội dung cần kiểm tra (yêu cầu của cán bộ 30/11/2026). Tệp mẫu có sheet `HD_Dien_giai_KiemTra`.
Sau khi điền xong số của KQ2.1, KQ2.2: viết nhận xét của hồ sơ vào `nhan_xet.json` (dạng `{"KQ2.1": {"tên sheet": ["câu"]}}`), rồi chạy cho từng tệp:
`python skills/phan-tich-ho-so-thue/scripts/dien_giai_kq2.py ghi <tệp KQ2> --nhan-xet nhan_xet.json --ngay <ngày>`; sau đó mở Excel tính lại và lưu.
Nội dung chung ở `references/dien-giai-kq2.json`. Nhận xét chỉ nêu số lấy từ sheet, gọi là điểm cần xác minh. Không chép nhận xét của hồ sơ khác. Dựng lại tệp thì chạy lại.

## KQ3 và bản gửi công ty
KQ3 kết luận thêm `Boc_tach_TNDN`, `Boc_tach_Cau_thanh`. Bản gửi công ty là tệp riêng. Bố cục: `skills/phan-tich-ho-so-thue/references/boc-tach-tndn-va-ban-gui-nnt.md`. Tệp giải trình 10 sheet có thông tin cảnh báo, không gửi ra ngoài.
