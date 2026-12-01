"""Thêm khối Diễn giải, Nhận xét, Nội dung cần kiểm tra ở cuối từng sheet KQ2.1, KQ2.2 (Thành Sen). Chỉ ghi chữ ở cột A, không đổi số liệu.

Chạy: python dien_giai.py <thư mục kết quả>. Chạy lại được: khối cũ bị xóa trước khi ghi mới.
"""
import math
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

TIEU_DE = "DIỄN GIẢI, NHẬN XÉT VÀ NỘI DUNG CẦN KIỂM TRA"
LUU_Y = "Soạn từ số liệu trên sheet và KQ3 v9 (30/11/2026). Đây là nhận xét hỗ trợ, chưa phải kết luận; số liệu sheet thay đổi thì phải rà lại phần chữ này."

KQ21 = {
"KQ2_Tong_hop_co": (
 ["Bảng gom các cờ máy của KQ2.1. Cờ chỉ cho biết điều kiện so sánh có xảy ra hay không, không phản ánh mức rủi ro. Mức và số tiền xem ở KQ3."],
 ["7 chỉ tiêu có bất thường (83 dòng), 4 chỉ tiêu chưa đủ nguồn.",
  "Bất thường tập trung ở: mua vào và thuế đầu vào lệch giữa các nguồn (GT04, GT05, GT06); tỷ trọng 5 nhà cung cấp lớn nhất; lao động 05-2 không khấu trừ 10%; thu nhập nhiều nơi.",
  "Doanh thu bán ra khớp giữa các nguồn; không nhà cung cấp nào trùng sheet F0."],
 ["Xử lý theo thứ tự: KQ2_Doi_chieu_GTGT, KQ2_NCC_mua_vao, KQ2_TNCN_LD2.",
  "Bổ sung nguồn cho 4 chỉ tiêu còn thiếu: tờ khai TNCN quý (TC22, TC23, LD01) và ngày cấp mã số thuế nhà cung cấp (HD05)."]),
"KQ2_Doi_chieu_GTGT": (
 ["Phần I: số trên tờ khai GTGT theo quý. Phần II: doanh thu bán ra theo hóa đơn điện tử, bảng kê, tờ khai, tờ khai TNDN và BCTC. Phần III: mua vào theo hóa đơn điện tử, bảng kê, tờ khai và đối chiếu thuế với phát sinh Nợ TK 133.",
  "Cột chênh lệch dương nghĩa là nguồn đứng trước lớn hơn nguồn đứng sau."],
 ["Doanh thu khớp cả 8 quý và khớp TNDN, BCTC: 8,152 tỷ (2024), 21,162 tỷ (2025).",
  "Thuế đầu ra Quý 3/2024: hóa đơn điện tử 118.146.400, bảng kê và tờ khai 133.335.000, lệch 15.188.600 (thuế bình quân tờ khai 9,03%). Số lệch này trùng với chênh lệch phát sinh Nợ TK 131 so hóa đơn bán của DHN Đắk Lắk năm 2024.",
  "Mua vào: hóa đơn điện tử lớn hơn tờ khai ở cả 8 quý (tổng chênh tuyệt đối khoảng 525,7 triệu; thuế khoảng 13,6 triệu), tức còn hóa đơn chưa kê khai khấu trừ. Bảng kê gần khớp tờ khai.",
  "TK 133 lệch bảng kê theo quý năm 2024 (Quý 2: -131,7 triệu; Quý 3: +12,7 triệu; Quý 4: +116,6 triệu), cả năm còn -2,4 triệu: nhiều khả năng do ghi sổ khác kỳ kê khai.",
  "Thuế còn được khấu trừ chuyển kỳ liên tục 8 quý: 635,2 triệu cuối 2024, 564,6 triệu cuối 2025. Tờ khai có điều chỉnh giảm 14,9 triệu (2024), điều chỉnh tăng 139,0 triệu (2025)."],
 ["Mở hóa đơn bán ra Quý 3/2024 cho DHN Đắk Lắk: thuế suất, tiền thuế trên hóa đơn so với bảng kê và sổ.",
  "Lập danh sách hóa đơn mua vào có trên hóa đơn điện tử nhưng không kê khai; hỏi lý do, xem có ghi vào chi phí không.",
  "Đề nghị bảng đối chiếu TK 133 với tờ khai theo từng hóa đơn cho Quý 2 đến Quý 4/2024.",
  "Xem tờ khai bổ sung và chỉ tiêu điều chỉnh [37], [38]; xem hàng tồn kho tương ứng số thuế còn được khấu trừ."]),
"KQ2_NCC_mua_vao": (
 ["Phần I so chính công ty với F0, F1, danh sách công an. Phần II tổng hợp. Phần III mỗi nhà cung cấp một dòng, chỉ so với sheet F0. Phần IV trạng thái đăng ký thuế theo danh bạ."],
 ["180 nhà cung cấp, mua chưa thuế 35,178 tỷ; không ai trùng F0; công ty không có tên trong F0, F1, danh sách công an.",
  "5 nhà cung cấp lớn nhất 22,953 tỷ, 65,25% (ngưỡng 50%). Riêng Đại Hoàng Dương 12,087 tỷ, 34,36%.",
  "25 nhà cung cấp có hóa đơn chỉ nằm ở một nguồn (bảng kê hoặc hóa đơn điện tử); riêng Vietcombank 95 hóa đơn.",
  "15 nhà cung cấp trạng thái đăng ký thuế không bình thường, mua 1,540 tỷ, thuế 123,5 triệu. Chưa thấy hóa đơn lập từ ngày đổi trạng thái trở đi."],
 ["Nhà cung cấp lớn: hợp đồng, biên bản giao nhận, phiếu cân hoặc vận chuyển, chứng từ thanh toán qua ngân hàng, quan hệ liên kết.",
  "Nhóm trạng thái bất thường (ưu tiên khoản lớn: Lê Nhân 617,3 triệu, An Bình 474,5 triệu): chứng minh giao dịch có thật tại thời điểm mua.",
  "Hóa đơn chỉ có một nguồn: tra lại trên cổng hóa đơn điện tử, xem đã kê khai và hạch toán chưa.",
  "Tra lại danh sách F0 và trạng thái nhà cung cấp trước khi kết luận vì dữ liệu cảnh báo thay đổi theo thời gian.",
  "HD05 (nhà cung cấp mới cấp mã số thuế) chưa tính: cần ngày cấp mã số thuế."]),
"IN07_NCC_CanhBao": (
 ["Kết quả tra cứu công ty và nhà cung cấp mua vào trên sổ cảnh báo rủi ro (khớp theo mã số thuế)."],
 ["Không có bản ghi nào cho công ty; không nhà cung cấp nào trong 180 trùng sheet F0 (sổ sửa ngày 30/11/2026)."],
 ["Kết quả 'không có' chỉ đúng tại ngày tra. Tra lại bản sổ mới nhất trước khi công bố kết luận và ghi ngày tra."]),
"KQ2_TNCN_LD2": (
 ["Phần I tổng hợp quyết toán; II thu nhập nhiều nơi; III định danh từng người; IV so tờ khai quý và chi phí lương; V thông tin sai hoặc không thống nhất; VI chưa có mã số thuế; VII dấu hiệu bảo hiểm và khấu trừ 10%."],
 ["Thu nhập chịu thuế trên quyết toán: 2,380 tỷ (2024), 2,230 tỷ (2025); thuế đã khấu trừ trên quyết toán bằng 0 cả hai năm.",
  "2024: cả 21 người phụ lục 05-2 không bị khấu trừ 10% (1,776 tỷ), trong đó 9 người có thu nhập nơi khác.",
  "2025: 15 trong 20 người phụ lục 05-1 không có bảo hiểm được trừ (1,657 tỷ), trong đó 8 người có thu nhập nơi khác.",
  "8 dòng thông tin sai hoặc không thống nhất, gồm 2 số căn cước đứng tên người khác giữa quyết toán và tra cứu.",
  "Phát sinh Có TK 334: 2,592 tỷ (2024), 2,276 tỷ (2025), cao hơn thu nhập trên quyết toán khoảng 212,6 triệu và 45,5 triệu. Ngoài ra phiếu PC0298 ghi 'chi lương' 900 triệu vào thẳng TK 6421: nếu đúng là lương thì chênh lệch 2025 khoảng 945,5 triệu."],
 ["Cam kết 02/CK-TNCN của người 05-2 và điều kiện được cam kết, nhất là người có thu nhập nơi khác.",
  "Hợp đồng lao động, bảng chấm công, bảng lương có chữ ký, chứng từ chi trả, danh sách đóng bảo hiểm xã hội: xác định người lao động có thật.",
  "Làm rõ PC0298 900 triệu: chi cho ai, có trên bảng lương và quyết toán TNCN không.",
  "Xác minh số căn cước, mã số thuế sai lệch trước khi tính lại TNCN hoặc loại chi phí.",
  "Đề nghị tờ khai TNCN quý (hiện chưa có) để chạy LD01, TC22."]),
}

KQ22 = {
"KQ2_Tong_hop_co": (
 ["Bảng gom các cờ máy của KQ2.2 (dữ liệu sổ công ty). Cờ không phải mức rủi ro."],
 ["7 chỉ tiêu có bất thường, 129 dòng; phần lớn là 50 phiếu chi tiền mặt và 68 cụm hóa đơn đạt ngưỡng.",
  "Cân đối nhập xuất tồn, tồn kho sổ so BCTC, giá vốn so BCTC đều khớp."],
 ["Ưu tiên: tiền mặt và công nợ; giá thành, mua không qua kho; hợp đồng lỗ và doanh thu không ghép được giá vốn.",
  "Cần sao kê ngân hàng 3 tài khoản mới xác minh được thanh toán không dùng tiền mặt."]),
"KQ2_511_632": (
 ["Bảng I so doanh thu TK 511 với giá vốn TK 632 theo năm. Bảng II ghép theo mã hợp đồng, giá vốn lấy từ bảng tổng hợp chi phí."],
 ["Tỷ lệ lãi gộp giảm từ 19,08% (2024) còn 12,80% (2025).",
  "Hai hợp đồng giá vốn lớn hơn doanh thu: hợp đồng 12/HĐKT/TS/2021 năm 2024 lỗ 31,3 triệu (mã hai sổ ghi khác nhau); hợp đồng 23/2024/DHNGL-TS năm 2025 lỗ 163,2 triệu trên doanh thu 5,653 tỷ.",
  "Lãi gộp chênh nhiều giữa các hợp đồng: hợp đồng 102 năm 2025 lãi 1,179 tỷ trên 2,190 tỷ (khoảng 54%), trong khi nhiều hợp đồng chỉ vài phần trăm.",
  "Doanh thu chưa ghép được giá vốn 180,1 triệu (14,2 triệu năm 2024; 165,9 triệu năm 2025); giá vốn ghi thẳng không gắn hợp đồng 100,6 triệu."],
 ["Hợp đồng, phụ lục, biên bản nghiệm thu, bảng tập hợp chi phí từng hợp đồng; tiêu thức phân bổ chi phí chung.",
  "Xem chi phí có bị chuyển giữa các hợp đồng hoặc giữa hai năm (so hợp đồng lãi rất cao với hợp đồng lỗ).",
  "Công ty xác nhận các mã gần giống có phải cùng một hợp đồng (HD12; 04/2025 HĐKT và KĐKT; 24/2024; 704).",
  "Khách hàng nhóm DHN chiếm tỷ trọng lớn: xét quan hệ liên kết và giá hợp đồng."]),
"KQ2_Kho_Gia_thanh": (
 ["Phần 1, 2 cân đối nhập xuất tồn NVL và thành phẩm. Phần 3 so tồn kho sổ (TK 152, 154, 155) với chỉ tiêu hàng tồn kho trên BCTC."],
 ["Nhập xuất tồn cân đối; tồn sổ khớp BCTC công ty cả hai năm.",
  "Hàng tồn kho trên doanh thu: 147% (2024), 58% (2025), vượt ngưỡng 30%.",
  "Cuối 2025 TK 152 bằng 0, toàn bộ tồn kho 12,270 tỷ là chi phí dở dang TK 154.",
  "BCTC 2025 dùng bản công ty ký 15/09/2026; bản trong dữ liệu cơ quan thuế ghi hàng tồn kho khác (khoảng 9,461 tỷ)."],
 ["Chi tiết dở dang theo từng hợp đồng: khối lượng đã nghiệm thu, đã xuất hóa đơn hay chưa; so với tiền khách hàng ứng trước.",
  "Biên bản kiểm kê cuối năm; lý do NVL về 0 cuối 2025 và đối chiếu phiếu xuất kho cuối năm.",
  "Yêu cầu công ty nộp BCTC bổ sung hoặc giải trình chênh lệch giữa hai bản BCTC 2025.",
  "Không có sổ số lượng một đơn vị tính thống nhất: không dùng tổng số lượng để kết luận."]),
"KQ2_NhapKho_HoaDon": (
 ["A: nhập kho theo xuất nhập tồn so TK 152 và sổ mua hàng. B: mua mã vật tư ghi thẳng chi phí. C: hóa đơn trên sổ lệch hóa đơn điện tử, bảng kê. D: cùng mã hàng nhưng đơn giá chênh lớn."],
 ["Nhập kho, Nợ TK 152 và sổ mua hàng khớp nhau.",
  "2025 có 53 dòng, 2,944 tỷ mua mã vật tư không qua kho: ghi TK 621 2,472 tỷ; TK 621 và 632 417,6 triệu; TK 241 55,3 triệu.",
  "37 dòng hóa đơn cần xem: 21 dòng giá trị khác hóa đơn điện tử, 14 dòng ghi nhập trước ngày hóa đơn (1 dòng có cả hai), còn lại sai số, thiếu số hoặc chỉ có trên bảng kê.",
  "40 mã hàng đơn giá mua chênh từ 1,5 lần, cao nhất khoảng 40 lần."],
 ["Mua không qua kho: hóa đơn, biên bản giao hàng tại công trình, người nhận, hợp đồng nào sử dụng; đối chiếu vận chuyển.",
  "Ghi nhập trước ngày hóa đơn: ngày giao hàng thực tế, thời điểm người bán lập hóa đơn.",
  "Đơn giá chênh lớn: xem hóa đơn gốc để loại sai đơn vị tính hoặc quy cách trước khi nghi nâng giá; ưu tiên mã giá trị lớn.",
  "Hóa đơn 3935 ghi nhầm số trên sổ thành 3955: đề nghị công ty điều chỉnh."]),
"KQ2_Gia_thanh_va_Dinh_muc": (
 ["Phần 1 tập hợp chi phí 621, 622, 627 vào TK 154. Phần 2 so giá vốn sổ với BCTC và xét biên lãi gộp."],
 ["Chi phí nguyên vật liệu trực tiếp: 9,514 tỷ (78,7%) năm 2024, 23,610 tỷ (94,0%) năm 2025; nhân công trực tiếp giảm từ 2,578 tỷ còn 1,341 tỷ dù doanh thu tăng 2,6 lần.",
  "Chi phí nguyên vật liệu trực tiếp 2025 lớn hơn xuất kho TK 152 (18,727 tỷ) khoảng 4,883 tỷ; một phần là mua không qua kho (2,944 tỷ, trong đó có phần ghi TK 632 và 241).",
  "Năm 2025 Nợ TK 154 lớn hơn 621 cộng 622 là 175,6 triệu; không có TK 627.",
  "Giá vốn sổ khớp BCTC công ty. Giá vốn trên doanh thu 80,9% rồi 87,2%. Bản BCTC 2025 ở cơ quan thuế ghi giá vốn 20,115 tỷ, khác bản công ty khoảng 1,662 tỷ."],
 ["Đề nghị bảng đối chiếu TK 621 theo nguồn: xuất kho, mua thẳng, khác; chứng từ của phần chênh.",
  "Chứng từ các bút toán ghi thẳng TK 154 175,6 triệu.",
  "Định mức vật tư theo hợp đồng và quyết toán vật tư (hiện chưa có số lượng sản phẩm, chưa kiểm được định mức).",
  "Giải trình nhân công giảm, vật tư tăng: thuê ngoài, thầu phụ, ghi lương vào tài khoản khác.",
  "Làm rõ hai bản BCTC 2025 và ảnh hưởng đến tờ khai quyết toán TNDN."]),
"KQ2_Cong_no_Tien_mat": (
 ["Phần 1 biến động công nợ 131, 331 (số thuần theo sổ cái, âm ở 131 là khách ứng trước). Phần 2 tài khoản ngân hàng. Phần 3a phiếu chi tiền mặt đạt ngưỡng, 3b hóa đơn mua cùng ngày cùng nhà cung cấp đạt ngưỡng.",
  "Ngưỡng thanh toán không dùng tiền mặt trong sheet: 20 triệu đến 30/06/2025, 5 triệu từ 01/07/2025."],
 ["Phải trả người bán (dư Có gộp) trên doanh thu 25,72% (2024), 13,89% (2025), vượt ngưỡng 10%.",
  "50 phiếu chi tiền mặt đạt ngưỡng, 8,642 tỷ, nhiều khoản là chi lương (không thuộc điều kiện của mua hàng hóa, dịch vụ). Trong đó 23 phiếu 1,834 tỷ cần xem tính được trừ (KQ3 TN18).",
  "68 cụm hóa đơn mua cùng ngày đạt ngưỡng, 15,334 tỷ, chưa đối chiếu chứng từ thanh toán.",
  "Cả 3 tài khoản ngân hàng chưa có sao kê; mới có sổ tiền gửi của công ty."],
 ["Sao kê có xác nhận của ngân hàng cho 3 tài khoản; ghép với 68 cụm hóa đơn để xác định khoản không thanh toán qua ngân hàng.",
  "Phiếu chi mua hàng đạt ngưỡng: loại thuế GTGT đầu vào và chi phí tương ứng nếu đúng là trả tiền mặt; đối chiếu chỉ tiêu B4 xem công ty đã tự loại chưa.",
  "Nguồn tiền mặt cho các khoản chi lớn (kiểm quỹ, phiếu thu, rút tiền ngân hàng); người nhận tiền trên phiếu lương.",
  "PC0298 900 triệu ghi 'chi lương' vào TK 6421: hồ sơ lương và đối chiếu TNCN."]),
"KQ2_CongNo_DoiTuong": (
 ["A: số dư cuối năm theo tổng hợp công nợ, sổ cái, BCTC công ty và BCTC ở cơ quan thuế. B, C: từng khách hàng, người bán so với hóa đơn điện tử. D, E: tiền trả lại khách hàng và người bán trả lại công ty."],
 ["Tổng hợp công nợ khớp BCTC công ty. BCTC 2025 ở cơ quan thuế lớn hơn nhiều: phải thu 3,888 tỷ, người mua trả trước 3,952 tỷ, trả trước người bán 4,890 tỷ, phải trả người bán 7,233 tỷ.",
  "Người mua trả trước 13,960 tỷ (cuối 2024), 8,773 tỷ (cuối 2025). Cuối 2025 gồm DHN 4,453 tỷ và Tân Tài Lộc 4,320 tỷ; khoản Tân Tài Lộc nhận từ 2024 chưa thấy hóa đơn bán.",
  "6 phiếu chi tiền mặt 1,980 tỷ trả lại khách hàng (PC0393 đến PC0398), nội dung phần lớn ghi chung 'Chi khác'.",
  "22 khoản 1,338 tỷ người bán trả lại tiền, chủ yếu thu bằng tiền mặt, nhiều khoản ghi hủy hợp đồng, hoàn cọc."],
 ["Tân Tài Lộc và các khoản nhận trước lớn: hợp đồng, tiến độ, biên bản nghiệm thu; công việc đã hoàn thành mà chưa xuất hóa đơn thì xét thời điểm tính doanh thu, thuế GTGT.",
  "Trả lại tiền bằng tiền mặt: biên bản thanh lý hợp đồng, xác nhận của người nhận, chứng từ tiền vào ban đầu.",
  "Tiền người bán trả lại: đã có hợp đồng, đặt cọc trước đó và có chuyển tiền thực tế không.",
  "Gửi thư xác nhận công nợ cho đối tượng số dư lớn và dư treo không phát sinh.",
  "Yêu cầu giải trình hai bản BCTC 2025 khác số dư công nợ."]),
}


def xoa_khoi_cu(ws):
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == TIEU_DE:
            for m in [m for m in ws.merged_cells.ranges if m.min_row >= r]:
                ws.unmerge_cells(str(m))
            dau = r - 1 if r > 1 and all(c.value is None for c in ws[r - 1]) else r
            ws.delete_rows(dau, ws.max_row - dau + 1)
            return


def them_khoi(ws, dien_giai, nhan_xet, can_kiem):
    xoa_khoi_cu(ws)
    rong, cuoi = 0.0, 1
    for c in range(1, ws.max_column + 1):
        w = ws.column_dimensions[L(c)].width or 9
        if rong >= 100 and rong + w > 135:  # vừa một màn hình, khỏi cuộn ngang
            break
        rong += w
        cuoi = c
    canh = Side(style="thin", color="BFBFBF")
    r = ws.max_row + 2

    def dong(text, dam=False, mau="000000", nen=None, co=10, nghieng=False):
        nonlocal r
        o = ws.cell(r, 1, text)
        o.font = Font(name="Times New Roman", size=co, bold=dam, italic=nghieng, color=mau)
        o.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        o.border = Border(left=canh, right=canh, top=canh, bottom=canh)
        if nen:
            o.fill = PatternFill("solid", fgColor=nen)
        if cuoi > 1:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cuoi)
        so_dong = max(1, math.ceil(len(text) / max(rong * 1.05, 20)))
        ws.row_dimensions[r].height = 15 * so_dong + 3
        r += 1

    dong(TIEU_DE, True, "FFFFFF", "1F4E78", 11)
    dong(LUU_Y, nghieng=True, mau="595959")
    for ten, muc, nen in (("A. Diễn giải cách đọc", dien_giai, "DDEBF7"), ("B. Nhận xét", nhan_xet, "E2EFDA"), ("C. Nội dung cần kiểm tra", can_kiem, "FFF2CC")):
        dong(ten, True, nen=nen)
        for i, t in enumerate(muc, 1):
            dong(f"{i}. {t}")


def main(thu_muc):
    for mau, noi_dung in (("KQ2.1_*v2.xlsx", KQ21), ("KQ2.2_*v2.xlsx", KQ22)):
        p = next(Path(thu_muc).glob(mau))
        wb = openpyxl.load_workbook(p)
        assert set(wb.sheetnames) == set(noi_dung), (p.name, wb.sheetnames)
        for ten in wb.sheetnames:
            them_khoi(wb[ten], *noi_dung[ten])
        wb.save(p)
        print("ghi", p.name, len(noi_dung), "sheet")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main(sys.argv[1])
