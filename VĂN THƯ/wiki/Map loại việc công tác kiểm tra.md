---
type: wiki
status: active
tags: [wiki, van-thu, map]
origin: javis-learned
created: 2026-12-02
updated: 2026-12-04
source: [[conversations/2026-12-02]], [[conversations/2026-12-04]]
---
# Map loại việc công tác kiểm tra

Bản 02/12/2026. Dùng để xếp file và theo dõi. **Không sắp lại cả cây ~35.000 file.** Anh đã chốt 3 đường dẫn đích cùng ngày.

Gốc: `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA`

Quy tắc: hộp thư đến `VAN THU` → đọc loại → ghi sổ đúng loại (nếu có) → copy vào thư mục đích. File chưa rõ để lại `VAN THU`. Trùng thì giữ 1 bản.

## 1. Loại trên Master (theo dõi)

Sheet `CONFIG` hiện có đúng 3 loại. Nguồn sự thật: `QL_CONG_TAC_KIEM_TRA_MASTER_2026.xlsx` sheet `DANH_SACH_THEO_DOI_CHUNG`.

| Loại công việc | Nhóm chủ loại | Hồ sơ / văn bản | Sổ kèm | Agent |
|---|---|---|---|---|
| KHBS | Kế hoạch kiểm tra | `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\` ; TB mời: `...\Bo sung\THONG BAO MOI\` ; hồ sơ từng DN: `...\Bo sung\<TEN>_<MST>\` | Master | `theo-doi-ke-hoach-kiem-tra`, `phong-van-thu` |
| Kiểm tra quyết toán | Kế hoạch kiểm tra | Kế hoạch/TB đồng loạt: `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Dau nam\MOI DONG LOAT\` ; dữ liệu QTOAN: `...\Dau nam\QTOAN\` ; hồ sơ DN đang làm và **QĐ công ty đã ký điện tử**: `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\` | Master + `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm` | `theo-doi-ke-hoach-kiem-tra` |
| Chuyên đề trường công lập | Chuyên đề | `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Chuyên de truong cong lap\` | Master | `theo-doi-chuyen-de` |

Nhận diện file:

- `TB_Moi_CCTT_*` → KHBS, thư mục `THONG BAO MOI`
- `TB_Moi_Giai_Trinh_*` + tên trường → Chuyên đề trường công lập
- MST/tên DN thuộc danh sách quyết toán → Kiểm tra quyết toán
- Quyết định của công ty đã ký điện tử → `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\` (folder DN nếu đã có)

## 2. Loại lưu trữ, không vào Master

Đã chốt trước: đóng/mở hóa đơn không gộp Master.

| Loại việc | Thư mục đích | Sổ riêng |
|---|---|---|
| Đóng / mở / ngưng sử dụng HĐ | `{GỐC}\2- HOA DON\2. DONG MO SU DUNG HDON\2026\` ; sổ và merge: `...\DANH SACH - THEO DOI\` | `Danh sach theo doi dong mo HD.xlsx` |
| Cảnh báo rủi ro HĐĐT / CBRR / CVRR (công văn mới) | `{GỐC}\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\HO SO MOI\` | `{GỐC}\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\Theo doi CVCBRR\SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx` |
| Công an chuyển đến và công văn trả lời | `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\1. CUNG CAP CONG AN NAM 2026\0. CV MOI` | `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx` |
| QĐ công ty đã ký điện tử | `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\` | |
| Thông báo mời giải trình chung (HKD, chênh lệch DT, rủi ro kê khai) | `{GỐC}\3- BAO CAO\1. THONG BAO MOI GIAI TRINH\` | `{GỐC}\So theo doi danh sach Thong bao moi.xlsx` (đang ở gốc) |
| Công văn DN giải trình thuế TNCN / eTax Mobile | `{GỐC}\3- BAO CAO\4. ETAX MOBLIE\2026\` | `{GỐC}\3- BAO CAO\4. ETAX MOBLIE\THEO DOI TIEN DO GIAI TRINH ETAX MOBILE.xlsx` |
| Xác minh hóa đơn | `{GỐC}\2- HOA DON\4. XAC MINH HOA DON\` | |
| Hệ số K | `{GỐC}\2- HOA DON\5. HE SO K\` | |
| Hóa đơn điện tử / cam kết MTT | `{GỐC}\2- HOA DON\3. HOA DON DIEN TU\` | |
| Báo cáo chuyên đề (GDLK, TMĐT, TNCN, cưỡng chế...) | `{GỐC}\3- BAO CAO\` đúng thư mục con cùng tên | |
| Hành chính nội bộ | `{GỐC}\4- HANH CHINH\` | |
| Văn bản hướng dẫn chính sách thuế, quy định, chỉ đạo kế hoạch | `{GỐC}\5- QUY DINH\<Năm>\Thang <MM>\` (theo ngày ban hành văn bản) | `{GỐC}\So_theo_doi_van_ban_quy_dinh.xlsx` (ghi số CV, ngày, cơ quan ban hành, trích yếu, nơi lưu) |
| Phôi mẫu TB/tờ trình CCTT | `D:\01. Cong tac kiem tra\PHOIMAU\` | |
| Tool / mẫu hồ sơ DN | `{GỐC}\MAU\` | |

## 3. File nguồn và hộp thư

| Vai trò | Đường dẫn hiện tại | Ghi chú |
|---|---|---|
| Hộp thư đến | `{GỐC}\VAN THU\` | 15 PDF phẳng ngày 02/12/2026 |
| Master | `{GỐC}\QL_CONG_TAC_KIEM_TRA_MASTER_2026.xlsx` | Từng chỉ định `0-VAN THU` nhưng thư mục đó **chưa có** |
| DB NNT (gốc công việc) | `{GỐC}\DB NNT.xls` | Bản khác: `...\00. Theo doi chung\DB NNT.xls` |
| Sổ TB mời giải trình chung | `{GỐC}\So theo doi danh sach Thong bao moi.xlsx` | |
| Sổ văn bản quy định / chính sách | `{GỐC}\So_theo_doi_van_ban_quy_dinh.xlsx` | Lưu tại gốc cùng nhóm sổ theo dõi |
| Không thuộc công việc | `{GỐC}\bitdefender_antivirus.exe` | Gỡ khỏi gốc |

## 4. Việc Javis không map

- Lịch sử 2023-2025 trong `1- KIEM TRA` / `2- HOA DON`
- Toàn bộ `4- HANH CHINH` và `5- QUY DINH` trừ khi anh đưa một file cụ thể
- Tạo loại Master mới khi chưa có dòng CONFIG

## 5. Đã chốt 02/12 - 04/12/2026

- CBRR/CVRR mới → `...\00_SO THEO DOI & BAO CAO\HO SO MOI\` (không dùng `03_BAN HANH CANH BAO RUI RO` làm hộp thư đến).
- Công an đến và công văn trả lời → `I:\...\0. CV MOI` (không dùng `2- HOA DON\...\01_HO SO CONG AN CHUYEN DEN`).
- QĐ công ty đã ký điện tử → `...\2026\1. TD\` (vào `0. BIEN BAN` của folder DN nếu đã có).
- Công văn DN giải trình TNCN / eTax Mobile → `...\3- BAO CAO\4. ETAX MOBLIE\2026\`.
- Văn bản hướng dẫn chính sách thuế, quy định, chỉ đạo kế hoạch → `...\5- QUY DINH\<Năm>\Thang <MM>\` và cập nhật vào sổ `{GỐC}\So_theo_doi_van_ban_quy_dinh.xlsx`.

## 6. Điểm còn mở

1. File nguồn (Master, DB NNT, sổ TB mời): để gốc, dồn vào `VAN THU`, hay tạo `0-VAN THU`.
2. Thông báo mời giải trình chung: thêm loại trên Master hay giữ sổ riêng.
3. PDF đã ký của **TB mời** KHBS/trường (khác QĐ công ty): cất cạnh bản Word hay tách thư mục.
---
