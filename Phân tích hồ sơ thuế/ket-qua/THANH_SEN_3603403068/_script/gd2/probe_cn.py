import inspect
import openpyxl
import build_kq22 as k

bc = k.bctc()
keys = sorted({key for key in bc if key[1] == "CDKT" and key[2] in ("131", "132", "133", "136", "211", "212", "311", "312", "319", "332", "333")})
for key in keys:
    print(key, f"{bc[key]:,.0f}")
print(sorted({key[1] for key in bc}))
so = {y: k.m.parse_so_cai(k.m.find_file(k.m.F21, y, "s03b"), y) for y in (2024, 2025)}
for y in so:
    for a in so[y]:
        if str(a).startswith(("131", "331")):
            print(y, a, so[y][a])
print("F21", k.m.F21)
for p in sorted(k.m.F21.parent.rglob("*")):
    if p.is_file():
        print(" ", p.relative_to(k.m.F21.parent), p.stat().st_size)
print(inspect.getsource(k.m.parse_so_cai)[:1800])
