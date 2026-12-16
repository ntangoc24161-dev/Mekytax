# Bóc tách chi phí TNDN và bản gửi công ty giải trình (Lệnh 3, sau lap_kq3.py)

Đúc từ hồ sơ đầu tiên (30/11 và 01/12/2026). Chat "chạy lệnh 3" chạy bước này luôn sau `lap_kq3.py`. Không đổi trạng thái, mức, số tiền của KQ3.

## Điều kiện đầu vào
Nhật ký chung, sổ cái, sổ chi tiết mua hàng, KQ2.1, KQ2.2, KQ3, tờ khai 03/TNDN (phụ lục 03-1A), bảng tổng hợp chi phí theo hợp đồng.
Thiếu nguồn nào thì ghi ở sheet, đẩy khoản liên quan vào "Chờ dữ liệu", không suy đoán.

## Hỏi cán bộ trước khi dựng (nếu chưa chốt cho hồ sơ này)
Mặc định đã chốt ở sổ nguyên tắc N09. Chỉ hỏi lại khi hồ sơ khác hẳn: chế độ kế toán, không có dở dang, không có sổ.

## Sheet `Boc_tach_TNDN` (trong KQ3 kết luận)
1. Tỷ lệ vào giá vốn, để ô sửa được: xuất TK 152 / (tồn đầu + nhập); TK 154 kết chuyển / (dở dang đầu + phát sinh).
2. Bảng theo giá trị hàng hóa, dịch vụ chưa thuế (năm mua) và bảng phần đã vào chi phí (năm tính).
3. Mục chi phí theo cách công ty kê khai trên 03-1A: giá vốn, bán hàng, quản lý, tài chính. Công ty chỉ kê "quản lý kinh doanh" thì để một mục đó.
4. Ba mức cộng riêng, KHÔNG cộng gộp:
   - **Khả năng cao:** chỉ ra được chứng từ và điều kiện pháp lý rõ (mua hàng, dịch vụ trả tiền mặt đạt ngưỡng).
   - **Cần giải trình:** có chứng từ nhưng cần hồ sơ (mua không qua kho, người bán trạng thái bất thường, lương tiền mặt ghi thẳng chi phí, ghi thẳng TK 154, 632, định danh lao động không khớp).
   - **Chờ dữ liệu:** chưa xác định được (cụm hóa đơn chờ sao kê, chênh TK 621 so xuất kho, lương phụ lục 05, lãi vay).
5. Doanh thu để bảng riêng, hai nhóm: có thể chưa ghi nhận (tiền ứng trước) và hợp đồng dưới giá vốn.
6. Bảng chi tiết từng chứng từ là nguồn cho SUMIFS.

## Sheet `Boc_tach_Cau_thanh`
Mục chi phí > mức > nhóm > từng chứng từ, mặt hàng, người; có tóm tắt đầu sheet, nhóm thu mở được. Tổng phải khớp sheet bóc tách.

## Bản gửi công ty (tệp riêng, không dùng tệp giải trình nội bộ)
- Sheet hướng dẫn, danh mục câu hỏi, và **sheet gộp theo nội dung** (thuế GTGT và hóa đơn; doanh thu và công nợ; giá vốn và chi phí; thanh toán và người bán; lao động và TNCN; lãi vay và tài sản), mỗi sheet chia phần theo câu. Không tách mỗi câu một sheet.
- Mỗi dòng có mã `câu.dòng`, cột "Giải trình của công ty" và "Chứng từ kèm theo".
- Ghi rõ từng số gồm hay chưa gồm thuế GTGT. Lời văn trung tính, là đề nghị làm rõ.
- **Không đưa vào:** danh sách cảnh báo F0, F1, Công an; mức rủi ro; số ước tính và tỷ lệ giả định; mã quy tắc; ghi chú nội bộ; thông tin của bên thứ ba lấy từ dữ liệu ngành thuế (tên người khác đứng căn cước, thu nhập ở nơi khác).
- Không tự điền số văn bản, thời hạn, chữ ký.
- Trước khi giao: `python skills/phan-tich-ho-so-thue/scripts/kiem_ban_gui.py <tệp>`, rồi mở xem và in thử.

## Lỗi đã gặp, phải kiểm
| Mã | Lỗi | Cách tránh |
|---|---|---|
| B1 | Sổ mua hàng bỏ trống mã số thuế, dòng bị rơi, người bán xếp sai nhóm | Đếm dòng trống MST; bổ sung theo tên đã đối chiếu hóa đơn điện tử |
| B2 | Lãi vay lấy phát sinh Nợ TK 635, chưa trừ ghi giảm | Lấy số thuần, khớp BCTC [22] |
| B3 | Một chứng từ cộng hai nhóm | Một chứng từ một nhóm, ưu tiên mức cao hơn |
| B4 | Mua không qua kho lấy cả chứng từ | Chỉ lấy phần mã vật tư, khớp số KH02 |
| B5 | Khoản đã tự loại ở chỉ tiêu B4 bị tính lại | Đối chiếu TK 811 với B4 trước |
| B6 | So hai tệp mà một bên gồm thuế, một bên chưa | Ghi rõ cơ sở số trước khi so |
| B7 | Tệp đang mở trong Excel, ghi không được | Kiểm khóa tệp; hỏi cán bộ đóng, không tắt Excel |
| B8 | Dựng lại KQ làm mất sheet thêm sau | Ghi lệnh dựng lại vào `DOC_TRUOC.md` của hồ sơ |

## Script dùng chung (`scripts/bo_dung/`)
Mỗi công ty một tệp `cau_hinh_ho_so.json` (chép từ `skills/kiem-tra-cong-ho-so/references/cau_hinh_mau.json`). Script không chứa số liệu của công ty nào.

```
python skills/phan-tich-ho-so-thue/scripts/bo_dung/chay.py <cau_hinh_ho_so.json> --thu <thư mục thử>   # chạy thử trước
python skills/phan-tich-ho-so-thue/scripts/bo_dung/chay.py <cau_hinh_ho_so.json>                      # ghi vào hồ sơ (có sao lưu)
```
Sau đó mở Excel tính lại, lưu; chạy `kiem_ban_gui.py` cho bản gửi.

**Cần có:** tờ khai XML, nhật ký chung và sổ cái từng năm, HĐĐT mua hoặc bảng kê, sổ chi tiết mua hàng, KQ2.1, KQ2.2, KQ3 theo bố cục chuẩn. Tên tệp KQ và nội dung KQ2 phải có MST.

**Chặn lẫn hồ sơ:** dừng nếu MST trong tờ khai XML khác MST cấu hình, tên tệp KQ không có MST, hoặc KQ2 không ghi MST. Mỗi lần chạy chỉ đọc một hồ sơ, không giữ dữ liệu giữa các lần. Không chép tệp cấu hình của công ty này sang công ty khác mà không thay đủ các trường.

**Nguồn thiếu:** in "NGUỒN CÒN THIẾU" và ghi đỏ ở đầu sheet; câu hỏi không có dữ liệu thì không sinh. Đọc phần này trước khi tin số.

**Câu hỏi riêng của hồ sơ** (không tự sinh được: tài sản cần xác nhận, hai bản BCTC, mã hợp đồng gần giống, thuế đầu ra lệch): khai ở `boc_tach.cau_hoi_rieng`, mỗi mục `{"nhom": "A..F", "noi_dung": "...", "chung_tu": "...", "dong": ["..."]}`.

**Giả định cần xem lại cho từng công ty:** ngưỡng thanh toán, thuế suất quy đổi tiền ứng trước, ngưỡng khoản ứng trước. Chế độ Thông tư 133 (TK 154 không qua 621) chưa được thử.

## Hồ sơ không có sổ mua hàng, doanh thu - giá vốn theo chứng từ
Khai `boc_tach.mo_rong: true` (module `bo_dung/mo_rong.py`): suy người bán từ nhật ký chung và bảng kê; thêm nhóm hóa đơn đã hủy, bị thay thế vẫn ghi sổ (mức khả năng cao); câu hỏi về hóa đơn chưa kê khai, MST người mua, [181] so [43], doanh thu trước ngày hóa đơn, giao dịch hai chiều, chứng từ dưới giá vốn, tồn kho lâu, quỹ tiền mặt, lao động.

| Mã | Lỗi | Cách tránh |
|---|---|---|
| B9 | Bảng kê ghi mỗi mặt hàng một dòng, một hóa đơn bị đếm thành cụm nhiều hóa đơn | Gộp theo số, MST, ngày trước khi tìm cụm |
| B10 | Số chứng từ trùng giữa các người bán, cộng gộp nhầm | Lập dòng theo từng hóa đơn, không theo số chứng từ |
| B11 | Bảng trống thì bộ đọc lấy lấn bảng phía sau | Kiểm cột Năm đúng kỳ |

Đã thử trên một hồ sơ Thông tư 133; thay thế câu "chưa được thử" ở dưới cho chế độ này. Test cũ 8/8 đạt; phần mở rộng chưa có test riêng.
