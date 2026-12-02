import build_kq22 as k, build_kq21 as g, ncc_status as st
h = g.invoices(k.K11, "IN01_HDDT", "MUA"); b = g.invoices(k.K12, "IN02_BangKe", "MUA")
for x in b:
    if st.so_(x["So_HD"]) in ("3955", "62278", "4140", "") and st.to_date(x["Ngay_HD"]).year == 2025 and (x["So_HD"] in (None, "") or st.so_(x["So_HD"]) in ("3955", "62278", "4140")):
        v = float(x["GT_chua_thue"] or 0); m = st.dig(x["MST_chuan"])
        c = [(y["So_HD"], str(y["Ngay_HD"])[:10], float(y["GT_chua_thue"] or 0)) for y in h if st.dig(y["MST_DoiTac_chuan"]) == m and abs(float(y["GT_chua_thue"] or 0) - v) <= 1000]
        print("BK", x["So_HD"], str(x["Ngay_HD"])[:10], m, v, "-> HDDT cung MST cung tien:", c[:4])
