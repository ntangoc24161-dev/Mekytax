---
name: Meky Office
description: "Lấy, tạo, sửa file Word, Excel trên Meky Office (office.meky.tech) rồi lưu về cho người dùng."
group: Năng suất
---

# Meky Office

## Khi nào dùng
Người dùng nhắc "Meky Office", "đưa lên office", "sửa file trên office".

## Lệnh (chạy bằng shell)
Đặt `M="/brains/Brain Default/skills/meky-office/meky.py"`.

- Xem danh sách: `python "$M" list --q "từ khóa"`
- Tải về: `python "$M" download <id> /tmp/ten-file.docx`
- Đưa file mới lên: `python "$M" upload <đường dẫn> --title "Tên tài liệu"`
- Lưu bản sửa vào tài liệu cũ: `python "$M" update <id> <đường dẫn>`

## Cách làm
- Tạo, sửa Word bằng thư viện `docx` (python-docx), Excel bằng `openpyxl`.
- Sửa file cũ: `list`, `download`, sửa đúng phần được yêu cầu, `update`.
- Nhiều tài liệu khớp tên thì hỏi lại, không đoán.
- Chỉ báo đã lưu khi lệnh in ra "Đã đưa lên" hoặc "Đã lưu phiên bản".

## Giới hạn
- Chỉ thấy tài liệu do tài khoản `tttos` tạo hoặc được chia sẻ. Không thấy thì nhờ người dùng chia sẻ cho `tttos` (quyền sửa).
- Không có lệnh xóa.
- Không sửa khi tài liệu đang mở trong trình soạn thảo: dặn người dùng đóng trước.
- Không đọc, in hay chép file cấu hình tài khoản.
- Chỉ đưa lên những file người dùng yêu cầu.

## Pitfalls
- openpyxl có thể làm mất biểu đồ, hình, macro: với file phức tạp hãy đưa lên thành tài liệu mới.
