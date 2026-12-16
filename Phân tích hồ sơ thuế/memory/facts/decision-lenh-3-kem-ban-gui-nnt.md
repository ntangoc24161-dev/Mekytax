---
type: decision
created: 2026-12-15
updated: 2026-12-15
source: chat 2026-12-15 (e357b727)
---
Chat "chạy lệnh 3" gồm KQ3 nội bộ rồi bản gửi công ty, chạy liền.

**Vì sao:** `lap_kq3.py` chỉ ra 3 tệp KQ3; `KQ3_Gui_NNT_Giai_trinh` do `bo_dung/chay.py`. Cán bộ phải hỏi thêm "lập bản gửi NNT" thì mới có tệp gửi công ty.

**Áp dụng:**
- (1) `lap_kq3.py --ver`
- (2) `bo_dung/chay.py --thu` rồi không `--thu`
- (3) `kiem_ban_gui.py`
- Ghi `tep_ket_qua.kq3_ban_gui`
- Tệp giải trình 10 sheet không gửi NNT
- Không gọi `chay_ho_so.py` khi chỉ chạy Lệnh 3
- Bổ sung `bo_sung_nop_lai` / `bo_sung_ncc_tncn` / `gop_sheet` vẫn là bước sau, khi có điều kiện
