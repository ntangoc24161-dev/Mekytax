"""v8: TN18 gồm thêm chi lương ghi thẳng chi phí, mua dịch vụ ghi 811, lệ phí (cán bộ chốt 30/11/2026); K8 không còn 'tạm'."""
from pathlib import Path

D = Path(__file__).parent
p = D / "build_kq3.py"
s = p.read_text(encoding="utf-8")
(D / "build_kq3.py.v7.bak").write_text(s, encoding="utf-8")


def sub(old, new):
    global s
    assert old in s, old[:80]
    s = s.replace(old, new)


for old, new in (('SUF.replace("_v2.", "_v7.")', 'SUF.replace("_v2.", "_v8.")'), ("SUF.replace('_v2.', '_v6.')", "SUF.replace('_v2.', '_v7.')"),
                 ("với bản v6", "với bản v7"), ('"Đổi so v6: "', '"Đổi so v7: "'), ('"Không đổi so v6"', '"Không đổi so v7"'), ('"A4": "v7"', '"A4": "v8"'),
                 ("K8: P03 10 triệu, P04 100 triệu (tạm)", "K8: P03 10 triệu, P04 100 triệu (cán bộ chốt giữ 30/11/2026)")):
    sub(old, new)
a = s.index('    cb = d["cash_buy"]')
z = s.index('        q="Giải trình các khoản mua hàng đạt ngưỡng đã chi bằng tiền mặt.")', a)
z = s.index("\n", z) + 1
s = s[:a] + '''    cb = d["cash_buy"]
    them = [c for c in d["cash"] if c not in cb and (c["so"] in ("PC0298", "PC0190", "NVK00031"))]
    assert len(them) == 3, [c["so"] for c in them]
    add("TN18", RUN, bool(cb), label="Sơ bộ", A="Phiếu chi tiền mặt đạt ngưỡng cần xem tính được trừ", Av=len(cb) + len(them), thr="P10/P11", tax="TNDN",
        B="Trong đó mua hàng, thuế đầu vào | khoản khác theo N06", Bv=f"{len(cb)} phiếu; {vn(sum(c['tien'] for c in cb))} | {len(them)} phiếu; {vn(sum(c['tien'] for c in them))}",
        V=sum(c["tien"] for c in cb + them), src=f"{K22}, KQ2_Cong_no_Tien_mat mục 3a", docs="Phiếu chi, hóa đơn, chứng từ chuyển khoản, bảng lương, tờ khai lệ phí",
        note="Gồm theo N06: PC0298 chi lương 900.000.000 ghi thẳng TK 6421; PC0190 mua dịch vụ ghi TK 811; NVK00031 lệ phí trước bạ. "
             "LƯU Ý: điều kiện thanh toán không dùng tiền mặt gắn với mua hàng hóa, dịch vụ; chi lương và lệ phí cần cán bộ xét theo quy định riêng, không mặc nhiên loại",
        q="Giải trình các khoản đạt ngưỡng đã chi bằng tiền mặt (mua hàng, dịch vụ, lương, lệ phí).")
''' + s[z:]
p.write_text(s, encoding="utf-8")

for src, dst in (("add_status_v7.py", "add_status_v8.py"), ("post_gt_v7.py", "post_gt_v8.py"), ("fix_s7_v7.py", "fix_s7_v8.py")):
    t = (D / src).read_text(encoding="utf-8")
    assert "2024-2025_v7.xlsx" in t, src
    (D / dst).write_text(t.replace("2024-2025_v7.xlsx", "2024-2025_v8.xlsx"), encoding="utf-8")

# bảng chi tiết trong tệp giải trình: thêm 3 phiếu vào bảng chi tiền mặt
s = p.read_text(encoding="utf-8")
sub('[[c["so"], c["ngay"], c["tk"], c["tien"], c["nd"], c["doi"], None] for c in d["cash_buy"]]',
    '[[c["so"], c["ngay"], c["tk"], c["tien"], c["nd"], c["doi"], None] for c in d["cash_buy"] + [x for x in d["cash"] if x["so"] in ("PC0298", "PC0190", "NVK00031")]]')
sub('"Phiếu chi tiền mặt mua hàng đạt ngưỡng"', '"Phiếu chi tiền mặt đạt ngưỡng cần xem (mua hàng, dịch vụ, lương, lệ phí)"')
p.write_text(s, encoding="utf-8")
print("ok")
