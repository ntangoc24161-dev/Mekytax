from pathlib import Path
p = Path("nk.py"); s = p.read_text(encoding="utf-8")
def sub(a, b):
    global s
    assert a in s, a[:60]
    s = s.replace(a, b, 1)
sub('    if not so:\n        why = "Không ghi số hóa đơn trên sổ mua hàng"', '''    typo = None
    if a is None:
        typo = next(((so2, v) for (m2, so2), vals in hddt.items() if m2 == mst and so2 != so for v in vals
                     if v[0] and d and abs((v[0] - d).days) <= 5 and abs(v[1] - value) <= 1000), None)
        if typo:
            a = (typo[1][1], typo[1][0])
    if typo:
        why = f"Số hoặc ngày trên sổ khác HĐĐT: HĐĐT là số {typo[0]} ngày {typo[1][0]:%d/%m/%Y}, cùng số tiền"
    elif not so:
        why = "Không ghi số hóa đơn trên sổ mua hàng"''')
sub('    inv_day = ref[1] if ref else d\n', '    inv_day = a[1] if a else (ref[1] if ref else d)\n')
sub('for w in (why or "Khớp").split("; "):', 'for w in ("Số, ngày ghi khác HĐĐT" if typo and w.startswith("Số hoặc") else w for w in (why or "Khớp").split("; ")):')
sub('order = ("Không thấy', 'order = ("Số hoặc ngày", "Không thấy')
p.write_text(s, encoding="utf-8")
