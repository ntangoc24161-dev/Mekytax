from pathlib import Path
def patch(name, pairs):
    p = Path(name); s = p.read_text(encoding="utf-8")
    for a, b in pairs:
        assert a in s, a[:60]
        s = s.replace(a, b, 1)
    p.write_text(s, encoding="utf-8")
patch("nk.py", [('value = sum(r["gt"] - r["ck"] for r in lines)', 'value = sum(r["gt"] - r["ck"] - r["gt_tra"] for r in lines)')])
patch("nk_ghi.py", [('shutil.copy2(KQ22, SCR / "KQ2.2_truoc_nhapkho.xlsx")', 'shutil.copy2(KQ22, SCR / "KQ2.2_truoc_nhapkho_2.xlsx")'),
                    ('assert SHEET not in wb.sheetnames', 'if SHEET in wb.sheetnames:\n    del wb[SHEET]'),
                    ('cần xem hóa đơn gốc.").font = NOTE', 'cần xem hóa đơn gốc. Chênh từ vài chục lần trở lên thường do ghi số lượng 1 cho cả lô, làm sai số lượng tồn kho.").font = NOTE')])
