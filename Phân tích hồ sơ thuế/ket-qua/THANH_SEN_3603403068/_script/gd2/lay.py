import sys, collections, pickle, re
G = r"C:\Users\NGOC\AppData\Local\Temp\claude\a2b4d22cdbbab54f\7ea293f8-02f5-4283-908d-3f219a02ab52\scratchpad\thanhsen\gd2"
sys.path.insert(0, G); sys.dont_write_bytecode = True
import build_books as m
import kq3_data as K
def tep(y, kw, loai=None):
    return next(p for p in m.F21.iterdir() if p.name.startswith(f"{y}_") and m.nfc(kw).lower() in m.nfc(p.name).lower() and not (loai and loai in p.name))
nkc, mua = [], []
for y in (2024, 2025):
    rows = m.rows_of(tep(y, "So_nhat_ky_chung", "S03b"))
    h = next(i for i, r in enumerate(rows) if "Số chứng từ" in [str(x) for x in r])
    H = [str(x) for x in rows[h]]
    for r in rows[h+1:]:
        d = dict(zip(H, r))
        if d.get("Số chứng từ") and d.get("Tài khoản"):
            nkc.append(dict(y=y, so=str(d["Số chứng từ"]).strip(), tk=str(d["Tài khoản"]).split(".")[0].strip(), du=str(d["TK đối ứng"]).split(".")[0], no=m.num(d["Phát sinh Nợ"]), co=m.num(d["Phát sinh Có"]), nd=str(d["Diễn giải"]), ngay=d["Ngày hạch toán"]))
    rows = m.rows_of(tep(y, "chi_tiet_mua_hang"))
    h = next(i for i, r in enumerate(rows) if "Số chứng từ" in [str(x) for x in r])
    H = [str(x) for x in rows[h]]
    for r in rows[h+1:]:
        d = dict(zip(H, r))
        if d.get("Số chứng từ") and (d.get("Mã số thuế") not in (None, "") or "OANH HẢI" in str(d.get("Tên nhà cung cấp")).upper()):
            mua.append(dict(y=y, so=str(d["Số chứng từ"]).strip(), hd=str(d["Số hóa đơn"]), mst=re.sub(r"\D", "", str(d["Mã số thuế"] or "")), ma_ncc=str(d["Mã số thuế"]).strip(), ncc=str(d["Tên nhà cung cấp"]), ngay=d["Ngày hóa đơn"], gt=m.num(d["Giá trị mua"]) - m.num(d.get("Chiết khấu")) - m.num(d.get("Giá trị trả lại")) - m.num(d.get("Giá trị giảm giá")), ma=str(d.get("Mã hàng")), ten=str(d.get("Tên hàng"))))
d = K.collect()
# sổ mua hàng bỏ trống mã số thuế của Oanh Hải (HĐĐT, bảng kê có MST 0318328265)
bo_sung = [x for x in mua if "OANH HẢI" in x["ncc"].upper() and not x["mst"].strip()]
for x in bo_sung:
    x["mst"] = "0318328265"
print("dong mua bo sung MST theo ten:", len(bo_sung), round(sum(x["gt"] for x in bo_sung)))
pickle.dump(dict(nkc=nkc, mua=mua, cash=d["cash"], clusters=d["clusters"], cash_buy=d["cash_buy"], status=d["status"], parts=d["parts"], id=d["id_issues"], stock=d["stock"], only_bk=d["only_bk"], so_cai={y: {k: d["so_cai"][y][k] for k in ("152","154") if k in d["so_cai"][y]} for y in (2024,2025)}), open(sys.argv[1], "wb"))
print("nkc", len(nkc), "mua", len(mua), sum(x["gt"] for x in mua if x["y"]==2024), sum(x["gt"] for x in mua if x["y"]==2025))
by = collections.defaultdict(list)
for l in nkc: by[(l["y"], l["so"])].append(l)
for so in ["PC0298","PC0190","NVK00031"] + [c["so"] for c in d["cash_buy"]]:
    for y in (2024,2025):
        ls = [l for l in by.get((y,so), []) if l["no"]]
        if ls: print(y, so, [(l["tk"], round(l["no"])) for l in ls], ls[0]["nd"][:50])
print("154 No khong tu 621/622:", [(l["y"], l["so"], l["du"], round(l["no"]), l["nd"][:40]) for l in nkc if l["tk"].startswith("154") and l["no"] and not l["du"].startswith(("621","622"))][:20])
print("632 No khong tu 154:", [(l["y"], l["so"], l["du"], round(l["no"]), l["nd"][:40]) for l in nkc if l["tk"].startswith("632") and l["no"] and not l["du"].startswith("154")][:20])
thieu = [x for x in mua if not by.get((x["y"], x["so"]))]
print("dong mua khong thay chung tu NKC:", len(thieu), sum(x["gt"] for x in thieu))
print("status", len(d["status"]), list(d["status"].items())[:1]); print("only_bk", d["only_bk"][:1]); print("so_cai154", {y: d["so_cai"][y].get("154") for y in (2024,2025)}); print("stock", {y: d["stock"][y]["tot"] for y in (2024,2025)})
