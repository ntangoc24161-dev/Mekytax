import sys, openpyxl
p = sys.argv[1]
wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
print("SHEETS:", wb.sheetnames)
wb.close()
