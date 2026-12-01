# Sổ nguyên tắc phân tích hồ sơ

Nơi duy nhất ghi quyết định của cán bộ khi phân tích. Skill khác chỉ trỏ tới đây.
Quy tắc: thêm dòng mới, không sửa dòng cũ; quyết định thay thế thì ghi "thay cho Nxx".

## A. Quyết định áp dụng chung

| Mã | Ngày | Nội dung | Nguồn |
|---|---|---|---|
| N01 | 19/10/2026 | IN03, IN04 chỉ chứa bản của cơ quan thuế (Q3, T7) | `SKILL.md` |
| N02 | 11/11/2026 | NCC: F0 gồm công ty bị cảnh báo rủi ro hoặc trong danh sách Công an; có xét F1; F0, F1 mức Cao | `skills/doi-chieu-ncc-mua-vao-rui-ro/SKILL.md` |

## B. Ngoại lệ theo hồ sơ (không tự áp cho hồ sơ khác)

| Mã | Ngày | Hồ sơ | Nội dung | Khác với |
|---|---|---|---|---|
| H01 | 30/11/2026 | THÀNH SEN 3603403068 | BCTC 2025 dùng bản công ty ký 15/09/2026 | N01 |
| H02 | 30/11/2026 | THÀNH SEN 3603403068 | NCC mua vào chỉ so sheet F0 của sổ cảnh báo rủi ro; không tính danh sách Công an, không F1 | N02 |
| H03 | 30/11/2026 | THÀNH SEN 3603403068 | Bộ kết quả trong brain là chính thức | |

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

D01 đến D07 mới được kiểm trên một hồ sơ (Thành Sen). Cán bộ xác nhận lại khi áp cho hồ sơ khác.

## D. Chờ cán bộ quyết định
- N01 và N02 có đổi theo H01, H02 cho mọi hồ sơ không.
- Phiếu chi lương ghi thẳng chi phí, phiếu mua dịch vụ ghi TK 811, lệ phí: có đưa vào TN18 không.
