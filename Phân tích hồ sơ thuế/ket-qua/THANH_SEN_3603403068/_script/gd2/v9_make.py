"""v9: đưa TN20 (khấu hao TSCĐ) vào chạy bằng sổ TSCĐ, TK 214 và BCTC (cán bộ yêu cầu 30/11/2026)."""
from pathlib import Path

D = Path(__file__).parent
p = D / "build_kq3.py"
s = p.read_text(encoding="utf-8")
(D / "build_kq3.py.v8.bak").write_text(s, encoding="utf-8")


def sub(old, new, n=None):
    global s
    assert old in s, old[:80]
    s = s.replace(old, new) if n is None else s.replace(old, new, n)


for old, new in (('SUF.replace("_v2.", "_v8.")', 'SUF.replace("_v2.", "_v9.")'), ("SUF.replace('_v2.', '_v7.')", "SUF.replace('_v2.', '_v8.')"),
                 ("với bản v7", "với bản v8"), ('"Đổi so v7: "', '"Đổi so v8: "'), ('"Không đổi so v7"', '"Không đổi so v8"'), ('"A4": "v8"', '"A4": "v9"')):
    sub(old, new)
sub('("TN10", "TN11", "TN13", "TN16", "TN20")', '("TN10", "TN11", "TN13", "TN16")')
sub('    add("TN12", RUN,', '''    kh = khau_hao()
    add("TN20", RUN, bool(kh["lech"]), label="Sơ bộ", period="2024-2025", tax="TNDN", A="Hao mòn trong năm: sổ TSCĐ | TK 214",
        Av=f"2024: {vn(kh['so'][2024])} | {vn(kh['tk214'][2024])}; 2025: {vn(kh['so'][2025])} | {vn(kh['tk214'][2025])}",
        B="Nguyên giá | hao mòn lũy kế cuối 2025 (BCTC)", Bv=f"{vn(bs[2025]['222'])} | {vn(abs(bs[2025]['223']))}",
        thr="Tính lại đường thẳng theo ngày; khung TT 45; ô tô đến 9 chỗ 1,6 tỷ", src="Sổ TSCĐ, sổ CCDC công ty; NKC đối chiếu sổ cái; BCTC [222], [223]",
        docs="Đăng ký xe, hóa đơn, biên bản giao nhận, thông báo phương pháp khấu hao",
        note="3 tài sản: không thấy lệch khấu hao, không có xe vượt 1,6 tỷ, thời gian trong khung (nhóm do người phân tích chọn). 2024 tính lại từ ngày và thời gian trên sổ 2025. "
             "CẦN XEM, chưa tính vào kết quả: 'Điện thoại' 33.892.444 và 'Máy tính' 41.194.444 (7/2025, 9/2025) ghi công cụ dụng cụ dù đơn giá từ 30 triệu; "
             "xe ghi 'ô tô 5 chỗ' hiệu Hilux cần xem đăng ký xe; chưa kiểm mục đích sử dụng tài sản")
    add("TN12", RUN,''', 1)
sub("def evaluate(d):", '''def khau_hao():
    """Tính lại khấu hao bằng script của skill khau-hao-tscđ; đọc bản chuyển xlsx của sổ công ty."""
    skill = OUT.parents[1] / "skills" / "khau-hao-tscđ" / "scripts"
    sys.path.insert(0, str(skill))
    sys.dont_write_bytecode = True
    import kiem_khau_hao as kk
    tep = next((OUT / "_script" / "xls2xlsx").glob("*2025_So_tai_san_co_dinh.xlsx"))
    ds = kk.doc_bang(kk.doc_dong(tep), "Mã TSCĐ", "Nguyên giá")
    wb = openpyxl.load_workbook(OUT / "NKC_Doi_chieu_3603403068_2024-2025.xlsx", read_only=True, data_only=True)["Doi_chieu_So_Cai"]
    tk214 = {int(r[0]): float(r[6]) for r in wb.iter_rows(values_only=True) if str(r[1]) == "214"}
    so_kh = {y: sum(kk.khau_hao_nam(kk.so(x["gia tri tinh kh"]), kk.so(x["thoi gian sd (thang)"]), kk.ngay(x["ngay bat dau tinh kh"]), y) for x in ds)
             for y in YEARS}
    kq, tong = kk.kiem_tscd(ds, 2025, {"OTOTOYOTA": "D1", "DT": "E2", "TIVIXR-85X90L": "E3"}, kk.doc_khung())
    so_kh[2025] = tong
    lech = list(kq) + [("KH07", y) for y in YEARS if abs(so_kh[y] - tk214[y]) > 5]
    assert len(ds) == 3, len(ds)
    return dict(so=so_kh, tk214=tk214, lech=lech)


def evaluate(d):''')
sub("import datetime as dt\nimport shutil\n", "import datetime as dt\nimport shutil\nimport sys\n")
p.write_text(s, encoding="utf-8")
for src, dst in (("add_status_v8.py", "add_status_v9.py"), ("post_gt_v8.py", "post_gt_v9.py"), ("fix_s7_v8.py", "fix_s7_v9.py")):
    t = (D / src).read_text(encoding="utf-8")
    assert "2024-2025_v8.xlsx" in t, src
    (D / dst).write_text(t.replace("2024-2025_v8.xlsx", "2024-2025_v9.xlsx"), encoding="utf-8")
print("ok")
