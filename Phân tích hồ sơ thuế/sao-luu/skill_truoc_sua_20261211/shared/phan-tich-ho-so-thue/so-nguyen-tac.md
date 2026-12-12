# Sổ nguyên tắc phân tích hồ sơ

Nơi duy nhất ghi quyết định của cán bộ khi phân tích. Skill khác chỉ trỏ tới đây.
Quy tắc: thêm dòng mới, không sửa dòng cũ; quyết định thay thế thì ghi "thay cho Nxx".

## A. Quyết định áp dụng chung

| Mã | Ngày | Nội dung | Nguồn |
|---|---|---|---|
| N01 | 19/10/2026 | IN03, IN04 chỉ chứa bản của cơ quan thuế (Q3, T7) | `SKILL.md` |
| N02 | 11/11/2026 | NCC: F0 gồm công ty bị cảnh báo rủi ro hoặc trong danh sách Công an; có xét F1; F0, F1 mức Cao. **Đã bị N03 thay** phần áp cho NCC mua vào | |
| N03 | 30/11/2026 | NCC mua vào CHỈ so sheet F0 của sổ CVCBRR; không lấy danh sách Công an, không xét sheet F1 cho NCC; NCC trùng F0 mức Cao. NNT vẫn tra F0, F1, Công an. Áp mọi hồ sơ, thay cho N02 | cán bộ chốt |
| N04 | 30/11/2026 | Các sheet và cột bổ sung khi làm hồ sơ đầu tiên là yêu cầu chuẩn cho mọi hồ sơ | `references/bieu-mau-bo-sung.md` |
| N05 | 30/11/2026 | Chuẩn hóa sổ nhật ký chung chạy trong bước chuẩn hóa dữ liệu khi có sổ kế toán; không có thì ghi thiếu nguồn rồi đi tiếp | workflow 3 giai đoạn |
| N06 | 30/11/2026 | TN18 gồm cả phiếu chi tiền mặt đạt ngưỡng cho: lương ghi thẳng chi phí (không qua TK 334), mua dịch vụ ghi chi phí khác (TK 811), lệ phí. Ghi nhãn "cần xem": điều kiện không dùng tiền mặt gắn với mua hàng hóa, dịch vụ; lương và lệ phí xét theo quy định riêng, không mặc nhiên loại | cán bộ chốt |
| N07 | 30/11/2026 | Giữ mốc K8: P03 = 10 triệu, P04 = 100 triệu (không còn ghi "tạm") | cán bộ chốt |
| N09 | 30/11/2026 | Sau KQ3 lập bóc tách chi phí TNDN và sheet cấu thành: ba mức cộng riêng; số dự kiến loại tính theo phần đã vào chi phí (tỷ lệ kết chuyển, sửa được); mục chi phí theo cách công ty kê khai; doanh thu gồm cả chưa ghi nhận và hợp đồng dưới giá vốn | `references/boc-tach-tndn-va-ban-gui-nnt.md` |
| N10 | 01/12/2026 | Gửi công ty bằng bản riêng, không chứa danh sách cảnh báo, mức rủi ro, số ước tính, mã quy tắc; các nội dung cùng chủ đề gộp một sheet chia phần | `references/boc-tach-tndn-va-ban-gui-nnt.md` |
| N11 | 30/11/2026 | KQ2.1, KQ2.2 có khối diễn giải, nhận xét, nội dung cần kiểm tra ở cuối từng sheet | `references/bieu-mau-bo-sung.md` |

## B. Ngoại lệ theo hồ sơ (không tự áp cho hồ sơ khác)

Ngoại lệ của từng hồ sơ chỉ ghi ở sổ trong brain đang làm hồ sơ đó, không ghi vào bản dùng chung.

| Mã | Ngày | Hồ sơ | Nội dung | Khác với |
|---|---|---|---|---|

## C. Quy tắc xử lý dữ liệu (rút từ lỗi đã gặp, đã có kiểm thử)

| Mã | Nội dung | Kiểm ở |
|---|---|---|
| D01 | Chỉ loại hóa đơn đã bị thay thế (mã 4) và đã hủy (mã 6); mã 1, 2, 3, 5 còn hiệu lực | `thu_vien.hoa_don_bi_loai` |
| D02 | Hóa đơn bán hàng không có giá chưa thuế thì lấy tổng thanh toán | `thu_vien.gia_tri_hoa_don` |
| D03 | Cùng MST, cùng tiền, ngày lệch tối đa 5 ngày: là ghi nhầm số, không tính thiếu, không cộng hai lần | `thu_vien.ghep_hoa_don` |
| D04 | Gộp bảng kê theo số, MST, ngày trước khi ghép | `thu_vien.gop_theo_hoa_don` |
| D05 | Dòng cộng của phần mềm không phải dữ liệu; mỗi bảng phải khớp dòng tổng của chính nó | cổng C05, C07, C08 |
| D06 | Công nợ xét số dư gộp theo từng đối tượng, không chỉ số thuần | cổng C05 |
| D07 | Mã đối tượng nội bộ ghép theo bí danh khai trong cấu hình hồ sơ | `thu_vien.ghep_doi_tuong` |

D01 đến D07 mới được kiểm trên một hồ sơ. Cán bộ xác nhận lại khi áp cho hồ sơ khác.

## D. Chờ cán bộ quyết định
