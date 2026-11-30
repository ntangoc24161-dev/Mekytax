# Handoff PNT 3603698904 (27/11)
- xml_all.py -> xml_all.json (153 unique XML); diff.py -> diff.txt (done, reviewed)
- 2026 amendments: GTGT input VAT [25] cut Q2/2020..Q3/2022 + Q3/2023 (~151.6m); Q4/2022 [38] removed 2,443,040; Q1/2020 output cut.
- TNDN A1 orig->latest: 2020 223,893,621->299,800,551; 2021 -258,960,126->131,199,253; 2022 3,255,323->105,025,220; 2023 -68,397,936->67,655,362; 2024 -59,357,356->58,168,626; 2025 -12,848,919->163,736,488
- BCTC re-filed 2020,2021,2023,2024; NOT 2022, 2025 (check consistency). 331, cash down; inventory up.
- Next: map VAT cuts to supplier invoices; verify new HDDT_BangKe; build KQ1(v3) KQ2.1 KQ2.2 KQ3 + 2 GD3 files.

## Update 27/11 (verified, supersedes earlier VAT-cut notes)
- Input VAT cuts 2026: 8 quarters Q2/20-Q4/20, Q1/21, Q4/21, Q1-Q3/22 = 151,503,628. Q3/23 L2 is not a cut.
- Cuts Q1/21, Q4/21, Q1-Q3/22 = TTN (0316125326) VAT exactly (20,930,151; 19,107,387; 18,646,995; 17,950,283; 14,885,728).
- Q2/21 (VAT 21,001,001) + Q3/21 (16,510,697) = 37,511,698: still in declared [25] (original equals 2.5 listing incl. TTN), no amendment. Net 375,116,981.
- NKC 2021 books TTN Q2/Q3 GROSS into 154 (76,917,592+74,912,586+79,180,833; 77,241,033+63,433,356+40,943,279) -> VAT possibly deducted AND capitalised (check TK 1331).
- NKC: TTN services into TK154: 2021 813,004,052; 2022 625,686,276. Paid by bank. 2020 payments 154,000,000 (09/09, 3388) and 217,000,000 (31/12). 1388/331 reclass: 2021 47,191,531 (nvk00171), 2023 261,697,259 (nvk00297).
- 2020 cuts net 205,000,000 + 197,272,727 + 197,558,117 = 599,830,844: removed invoices not in any provided listing (2.5 2020 files = post-amendment). Supplier unidentified.
- Gui cty.xlsx lists every TTN line twice (21 unique).
- Parser: records with non-empty 'dup' are valid (dup = list of duplicate paths). Do not skip them.
