import contextlib, io, runpy
import kq3_data as K
with contextlib.redirect_stdout(io.StringIO()):
    q = runpy.run_path("q12.py")
d = K.collect()
mine = {(key[0], key[1]): e for key, e in q["buy"]}
theirs = {(c["ngay"].date() if hasattr(c["ngay"], "date") else c["ngay"], str(c["so"])): c for c in d["cash_buy"]}
for key in sorted(set(mine) - set(theirs)):
    print("chi co o kiem lai:", key, f"{mine[key]['amt']:,.0f}", sorted(mine[key]["tk"]), mine[key]["dg"][:70])
for key in sorted(set(theirs) - set(mine)):
    print("chi co o KQ:", key, theirs[key]["tien"], theirs[key]["tk"])
for c in d["cash"]:
    key = (c["ngay"].date(), str(c["so"]))
    if key in mine and key not in theirs:
        print("   trong danh sach chi tien mat, phan nhom:", c["nhom"])
