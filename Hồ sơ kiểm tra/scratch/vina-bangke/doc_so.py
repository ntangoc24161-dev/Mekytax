# -*- coding: utf-8 -*-
import io, openpyxl
from openpyxl.utils import get_column_letter
P = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
wb = openpyxl.load_workbook(P, keep_vba=True)
ws = wb['01_DA_BAN_HANH']
o = io.open("scratch/vina-bangke/so.txt", "w", encoding="utf-8")
for c in range(40, 65):
    cl = ws.cell(row=22, column=c)
    o.write("%s (cot %d) [%s] = %r  fmt=%s\n" % (get_column_letter(c), c, ws.cell(row=4, column=c).value, cl.value, cl.number_format))
o.close()
print("OK")
