import sys,shutil; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
d=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN"
p=d+r"\Bang tinh.xlsx"
shutil.copy2(p,d+r"\Bang tinh.bak-truoc-tro-lai-cong-thuc-20261218.xlsx")
wb=openpyxl.load_workbook(p)
S="'BANG KE KO HOP LE '"
new={
 ("DTCHEP","E305"):f"={S}!H15",
 ("DTCHEP","E314"):f"=-{S}!G15",
 ("DTCHEP","E335"):f"={S}!H18",
 ("DTCHEP","E344"):f"=-{S}!G18",
 ("TINH PHAT + CHAM NOP (C T)","C58"):f"={S}!H13",
 ("TINH PHAT + CHAM NOP (C T)","C60"):f"={S}!H14",
 ("TINH PHAT + CHAM NOP (C T)","C66"):f"={S}!H17",
}
for (sh,cell),f in new.items():
    ws=wb[sh]; print(f"{sh}!{cell}: {ws[cell].value}  ->  {f}"); ws[cell]=f

# xoa du lieu sheet (2) dong 12-19, giu khung va chu ky
s2=wb["BANG KE KO HOP LE  (2)"]
for r in range(12,20):
    for c in range(1,10):
        cl=s2.cell(r,c)
        if cl.__class__.__name__!="MergedCell": cl.value=None
wb.save(p)
print("saved")

wb2=openpyxl.load_workbook(p)
for ws in wb2.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value,str) and c.value.startswith("=") and "BANG KE" in c.value.upper():
                print(f"{ws.title}!{c.coordinate} = {c.value}")
print("--- (2) rows 12-19 ---")
w2=wb2["BANG KE KO HOP LE  (2)"]
for r in range(12,20): print(r,[w2.cell(r,c).value for c in range(1,10)])
