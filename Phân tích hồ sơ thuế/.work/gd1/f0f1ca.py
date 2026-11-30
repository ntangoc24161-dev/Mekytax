import openpyxl, os
MST = "3603698904"
CV = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\Theo doi CVCBRR\SoTheoDoi_CV_CanhBaoRuiRo_Thue.xlsx"
CA = r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx"
for label, p in [("CV", CV), ("CA", CA)]:
    print(label, "exists:", os.path.exists(p), "\\?\\" in p)
    print(" ", os.path.exists("\\?\\" + p))
