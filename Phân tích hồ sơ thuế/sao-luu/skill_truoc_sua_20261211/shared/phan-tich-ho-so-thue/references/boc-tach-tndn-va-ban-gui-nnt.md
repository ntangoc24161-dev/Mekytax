# Bóc tách chi phí TNDN và bản gửi công ty giải trình (sau KQ3)

Đúc từ hồ sơ đầu tiên (30/11 và 01/12/2026). Làm sau khi KQ3 đã chốt. Không đổi trạng thái, mức, số tiền của KQ3.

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

## Script
Chưa có bộ dựng chung. Bản của hồ sơ đầu tiên nằm ở `ket-qua/<hồ sơ>/_script/` (`lay.py`, `boc_tach.py`, `cau_thanh.py`, `gui_nnt.py`), có số và mã hợp đồng viết thẳng trong mã: hồ sơ mới phải thay hết các hằng số, không chạy nguyên.
