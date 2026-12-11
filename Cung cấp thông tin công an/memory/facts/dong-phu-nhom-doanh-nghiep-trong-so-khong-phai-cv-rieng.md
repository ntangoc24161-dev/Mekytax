---
type: business
provenance: source
origin: javis-learned
created: 2026-12-10
updated: 2026-12-10
---
Trên sổ Bao_cao_cong_van.xlsx (sheet NHAP_HO_SO), một công văn có nhiều doanh nghiệp được ghi thành dòng đầu nhóm (mang số CV, ngày, hạn, trạng thái) và các dòng phụ bên dưới (chỉ có MST, tên DN, tổ KT). Dòng phụ thiếu số CV và hạn là đúng cấu trúc sổ, không phải công văn thiếu thông tin và cũng không tự động đã quá hạn. Ví dụ: dòng 819 và 820 thuộc nhóm CV 883/ANĐT (dòng đầu là dòng 816), không phải công văn riêng. Khi báo cáo, lấy số CV và hạn từ dòng đầu nhóm. Xem thêm [[ghi-so-nhap-ho-so-cv-dong-dn-dinh-kem]].

**Vì sao:** Javis đã nhận nhầm hai dòng phụ là công văn không có số và kết luận "hạn đã quá" khi chưa kiểm chứng, dẫn tới câu trả lời sai.

**Áp dụng:** Trước khi kết luận một dòng thiếu số CV hoặc hạn, kiểm tra xem dòng đó có thuộc nhóm nào phía trên không, rồi mới báo cáo.
