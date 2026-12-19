import io, openpyxl
p=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\Bang tinh.xlsx"
wb=openpyxl.load_workbook(p)
o=io.open("scratch/vina-bangke/inspect.txt","w",encoding="utf-8")
for nm in ['BANG KE KO HOP LE ','BANG KE KO HOP LE  (2)']:
    ws=wb[nm]
    o.write("=== %r dims=%s\n"%(nm,ws.dimensions))
    o.write("merges: %s\n"%sorted(str(m) for m in ws.merged_cells.ranges))
    o.write("colwidth: %s\n"%{k:v.width for k,v in ws.column_dimensions.items()})
    for r in [10,11,12,13,14,42,43]:
        for c in range(1,10):
            cl=ws.cell(row=r,column=c)
            o.write("  %s font=(b=%s,sz=%s,name=%s) align=(h=%s,v=%s,wrap=%s) fmt=%s border=(l=%s,r=%s,t=%s,b=%s)\n"%(
                cl.coordinate,cl.font.bold,cl.font.size,cl.font.name,cl.alignment.horizontal,cl.alignment.vertical,cl.alignment.wrap_text,cl.number_format,
                cl.border.left.style,cl.border.right.style,cl.border.top.style,cl.border.bottom.style))
        o.write("  --- row %d height=%s\n"%(r,ws.row_dimensions[r].height))
o.close()
