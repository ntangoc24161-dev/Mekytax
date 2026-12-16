---
superseded_by: alias-drive-cungcapthongtin-mac-dinh-noi-lai-2026-12-15
type: decision
provenance: user
origin: chat
created: 2026-11-05
updated: 2026-12-07
source: chat 2026-12-07 (web dashboard)
---
**Quyết định chốt 07/12/2026:** Brain `Cung cấp thông tin công an` **mặc định làm việc trên Google Drive** của mail **`cungcapthongtin.tcs3tdn@gmail.com`**.

- Account Composio bắt buộc: **`googledrive_ralph-urbane`** (alias đã đặt: `cungcapthongtin-mac-dinh`, tên hiển thị `co so 3 Thue`).
- Phạm vi: **mọi** thao tác Drive của brain này (CV MOI, thư mục năm 2026, sổ `Bao_cao_cong_van.xlsx` fileId `1OWkt_HFG4Ew-i5Gf9FpXD71gPGsXmXph`, tìm/tải/ghi/MOVE file).
- Kiểm chứng 07/12/2026 16:51: account **ACTIVE**, đọc được (GET_ABOUT + folder 259).

**Giới hạn kỹ thuật:** Composio dùng chung nhiều brain; cờ `is_default` toàn cục vẫn có thể là mail khác (`googledrive_attach-speos` = `ntangoc2416@gmail.com`). Composio **không** có API đặt default theo từng brain. Vì vậy quy tắc brain này là: **luôn truyền rõ** `account=googledrive_ralph-urbane`, không bao giờ dựa vào default Composio.

**Vì sao:** Chủ yêu cầu brain này mặc định làm việc trên Drive cungcapthongtin; folder/sổ hồ sơ CA chỉ ghi được đúng account này.

**Áp dụng:** Mỗi lần gọi tool Drive (FIND/LIST/DOWNLOAD/UPLOAD/MOVE/CREATE) trong brain này phải kèm `account` đúng mail cungcapthongtin. Kiểm chứng 08/12/2026: danh sách Composio hiện hiện `cungcapthongtin-mac-dinh` (không còn slug `googledrive_ralph-urbane`); truyền `account` **trong từng phần tử tools[]** của `COMPOSIO_MULTI_EXECUTE_TOOL`. Không dùng `attach-speos`, `baggy-mesail` hay account khác cho hồ sơ CA trừ khi chủ chỉ định rõ.


## Lịch sử
- [2026-12-15] Bị thay thế bởi [[alias-drive-cungcapthongtin-mac-dinh-noi-lai-2026-12-15]] (user đổi thông tin).
