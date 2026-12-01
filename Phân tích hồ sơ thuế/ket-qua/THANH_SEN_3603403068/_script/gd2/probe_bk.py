import build_kq22 as k, build_kq21 as g
bk = g.invoices(k.K12, "IN02_BangKe", "MUA") + g.invoices(k.K12, "IN02_BangKe", "BAN")
for key in ["ĐỒNG TIẾN PHÁT", "PHÚ TỨ", "KỸ THUẬT DDD", "HẢI NGỌC", "LIỄU PHÚ VINH", "THANH HÒA PHÁT", "TÍN ĐẠT", "MINH HÙNG", "QUỐC PHÚ", "TÂN TÀI LỘC", "TÂN HƯNG", "MỸ VIÊN", "HẢI DŨNG", "LỘC PHÁT II", "HOÀNG ANH KHOA", "PHAN THIẾT"]:
    hit = [x for x in bk if key in str(x.get("Ten_DoiTac")).upper()]
    print(key, len(hit), [(x["Chieu"], x["Nam"], x["So_HD"], round(float(x["GT_chua_thue"] or 0))) for x in hit][:4])
