import io, sys, docx
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
VINA = r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\16. VINA MINH PHAT\0. BIEN BAN\TONG HOP.docx"
PHOI = r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
dv = docx.Document(VINA); dp = docx.Document(PHOI)
print('--- VINA 652,653,655 ---')
for i in (652,653,655): print(i, '>>', dv.paragraphs[i].text)
print('--- PHOI 647,651,654,657 ---')
for i in (647,651,654,657): print(i, '>>', dp.paragraphs[i].text)
