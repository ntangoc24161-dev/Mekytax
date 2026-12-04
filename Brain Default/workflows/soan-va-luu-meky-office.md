---
type: workflow
name: Soạn và lưu lên Meky Office
slug: soan-va-luu-meky-office
status: 'on'
group: Vận hành
description: Soạn hoặc sửa file Word, Excel theo yêu cầu, lưu lên Meky Office và kiểm lại.
steps:
  - agent: thu-ky-meky-office
    task: "Dùng skill meky-office. Nếu yêu cầu sửa tài liệu có sẵn thì tìm và tải về; nếu tạo mới thì soạn file .docx hoặc .xlsx trong /tmp. Sau đó update hoặc upload lên Meky Office. Yêu cầu: {{input}}"
  - agent: thu-ky-meky-office
    task: "Dùng skill meky-office tải lại tài liệu vừa lưu, đọc kiểm nội dung so với yêu cầu ({{input}}). Báo ngắn: tên tài liệu, id, phiên bản, chỗ còn thiếu. Không đưa lên thêm bản mới. Kết quả bước trước: {{prev}}"
updated: '2026-12-04'
---

## Cách dùng
Chạy quy trình rồi nhập yêu cầu, ví dụ "Tạo thông báo họp thứ Hai lúc 8 giờ". File hiện ở https://office.meky.tech/ trong mục Được chia sẻ.
