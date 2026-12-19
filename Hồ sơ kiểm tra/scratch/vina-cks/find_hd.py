import openpyxl, io, os, glob
root = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT"
out = io.open("scratch/vina-cks/hd.txt","w",encoding="utf-8")
for dp,dn,fn in os.walk(root):
    for f in fn:
        if f.lower().endswith((".xlsx",".xls")) and ("mua" in f.lower() or "bang ke" in f.lower() or "hoa don" in f.lower() or "hddt" in f.lower()):
            out.write("FILE %s\n" % os.path.join(dp,f))
out.close()
