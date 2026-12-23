---
name: Phát hành đồng loạt thông báo giải trình TT 03, 06
description: "Lập bộ phát hành đồng loạt và thông báo mời giải trình TT 03, 06: tờ trình, công văn, danh sách, trộn thư theo từng lần mời."
group: Tài chính
---

# Phát hành đồng loạt thông báo mời giải trình trạng thái 03, 06

## Khi nào dùng

- "Lập thông báo phát hành đồng loạt", "tạo bộ phát hành trạng thái 06 lần 2".
- "Lập thông báo mời giải trình 03, 06", "trộn thư mời giải trình".
- "Có đợt danh sách mới, chạy lại bộ phát hành".

## Chuẩn bị

Thư mục gốc (gọi là X):
`G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\3. Xu ly 03,06\`

| Thứ | Vị trí | Vai trò |
|---|---|---|
| Phôi gốc | `X\MOI DONG LOAT\PHOI_GOC\` | Muốn sửa mẫu thì sửa ở đây |
| Danh sách gốc | Excel `DS_MailMerge_TB_Moi_GiaiTrinh_TT03_06_...xlsx`, sheet `Phan1_Con_moi` (bản đang dùng ở `X\2026.12.21\`) | Người còn phải mời |
| Bộ xuất ra | `X\MOI DONG LOAT\Bo_phat_hanh\TT0{3,6}\Lan_n\` | Không sửa mẫu ở đây, chạy lại là ghi đè |

Hỏi người dùng nếu chưa có: **ngày ban hành thông báo mời** (ngày tô đỏ trên công văn, người dùng chỉ định, không tự đặt).

Máy cần Word, Excel và các gói Python `openpyxl`, `lxml`, `pywin32`.

Nếu phải lập mới hoặc cập nhật danh sách gốc (đợt mới, đổi trạng thái, xác định lần mời): đọc [references/lap-danh-sach.md](references/lap-danh-sach.md) trước.

## Cách chạy

Chạy từ thư mục skill này:

```
python -X utf8 scripts/dung_bo_phat_hanh.py --moi "<X>\MOI DONG LOAT" --danh-sach "<file DS_MailMerge...xlsx>" --ngay dd/mm/yyyy
```

- `--ghi-de`: bắt buộc khi bộ đã có. Hỏi trước nếu người dùng có thể đã sửa tay tờ trình hay công văn, vì sẽ mất.
- `--ra <thư mục tạm>`: chạy thử, không đụng bộ thật.

Mỗi thư mục lần mời gồm:

1. Tờ trình (bảng STT, MST, tên NNT).
2. Công văn phát hành đồng loạt.
3. Danh sách Word, mỗi công ty 1 dòng.
4. Excel nguồn trộn thư và **1 file Word trộn thư**. Không tách thông báo từng công ty, không xuất danh sách dạng Excel.

## Quy trình

1. Kiểm danh sách gốc còn đúng (có thay đổi trạng thái, đợt mới thì cập nhật trước).
2. Chốt ngày ban hành với người dùng.
3. Chạy thử với `--ra` tạm, đọc số NNT, số trang, số lỗi.
4. Chạy thật. Người dùng đang mở file nào thì script dừng, nhờ đóng rồi chạy lại.
5. Báo ngắn: số NNT từng trạng thái và lần mời, lỗi còn lại, chỗ người dùng phải điền.
6. Nhắc người dùng điền số và ngày văn bản đồng loạt: sheet `Nhap_chung`, ô B1 và B2, lưu, **đóng Excel** rồi mở file Word trộn thư.

## Quy ước đã chốt (không tự đổi)

- Ký tên: Nguyễn Thị Lệ An. Căn cứ quy trình: QĐ 1161/QĐ-CT ngày 14/08/2026. Hai mục này nằm sẵn trên phôi.
- Công văn giữ đúng phôi, chỉ đổi: ngày tô đỏ, số lượng, số lần trong ngoặc. Ngày đầu công văn để trống.
- Trích yếu tờ trình và danh sách: chữ thường, đậm, không in nghiêng, không ghi trạng thái hay số lượng.
- Đề xuất của cán bộ giải quyết: không ghi số lượng, trạng thái, lần mời.
- Thời kỳ kiểm tra (TT03), số thông báo, thời gian làm việc: để trống.
- NĐD, CCCD, SĐT: chỉ lấy từ danh bạ, thiếu thì để trống. Không đoán.
- Ghi đè lên file cũ, không tạo bản sao lưu hay tên mới.

## Bẫy

- Không chạy lại các script tạm cũ (`build_bo_phat_hanh_dong_loat.py`): nó xóa cả `Bo_phat_hanh` và ghi đè phôi gốc.
- Sửa phôi làm mất chữ mốc ("V/v", "Ngày", "Số lượng", "Về việc", "- Nội dung công việc", "- Đề xuất của cán bộ", "DANH SÁCH") thì script dừng và báo. Sửa script theo phôi, đừng sửa ngược phôi của người dùng.
- Tên trường `«...»` mới trên phôi thông báo phải trùng tên cột trong danh sách gốc.
- Chạy lại chỉ giữ giá trị điền tay ở `Nhap_chung` và các cột `So_TB`, `Thoi_gian_lam_viec`, `Ten_CCV`, `SDT_CCV`, `Thoi_ky_kiem_tra`. Sửa tay cột khác thì phải sửa ở danh sách gốc.
- Dòng đồng loạt thêm vào đầu thông báo có thể đẩy chữ ký sang trang 2. Script báo lệch số trang (chuẩn: TT03 1 trang, TT06 2 trang). Thu nhỏ dòng trống trên phôi rồi chạy lại.

## Kiểm chứng

- Script in `0 lỗi` cho mọi nhóm: số thông báo trộn bằng số dòng, có MST, tên, địa chỉ, NĐD đúng người, không còn trường sót.
- Tổng NNT các nhóm bằng số dòng `Phan1_Con_moi`.
- Mở xem bằng mắt ít nhất 1 thông báo mỗi trạng thái trước khi trình ký.
