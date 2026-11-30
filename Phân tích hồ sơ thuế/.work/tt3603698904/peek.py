import openpyxl, io, re, os, json, glob, warnings
warnings.filterwarnings('ignore')
B="G:/Other computers/My Laptop/1. CONG TAC KIEM TRA/1- KIEM TRA/1. KIEM TRA TAI TRU SO NNT/2026/Dang kiem tra/KE HOACH/PHUC_NGUYEN_TIEN_3603698904"
def lp(p): return chr(92)*2+'?'+chr(92)+os.path.abspath(B+'/'+p)
def rd(p): return open(lp(p),'rb').read()
def peek(p,n=6,w=8):
    try: d=rd(p)
    except Exception as e: print('## READ ERR',p,e); return
    print('## FILE',p,len(d),repr(d[:8]))
    if d[:2]==b'PK':
        try:
            wb=openpyxl.load_workbook(io.BytesIO(d),read_only=True,data_only=True)
        except Exception as e:
            import zipfile; print('ZIP',zipfile.ZipFile(io.BytesIO(d)).namelist()[:8]); return
        for ws in wb.worksheets[:4]:
            rows=[r for r in ws.iter_rows(values_only=True) if any(v is not None for v in r)]
            print(' [%s] %d'%(ws.title,len(rows)))
            for r in rows[:n]: print('   ',[str(v)[:28] for v in r if v is not None][:w])
    else:
        t=d.decode('utf-8','ignore'); 
        print('  ', re.sub(r'\s+',' ',re.sub(r'<[^>]+>',' ',t))[:500] if not d[:4]==b'\xd0\xcf\x11\xe0' else 'OLE xls')
S='2. HO SO NNT CUNG CAP/2.1. So ke toan tong hop va chi tiet/'
for f in ['BCTC   bo sung','BCTC   bo sung .xls','BCTC   bo sung .xlsx','TB01   bo sung','Lich su cty Tam Thien Ni.XLSX','danh sách lọc lại.xlsx']: peek(S+f)
peek('3. DU LIEU BO SUNG & TRA CUU QLT/3.4. Giai trinh & Ho so bo sung/Gui cty.xlsx',4)
peek('1. DU LIEU THO NGANH THUE/1.2. Hoa don dien tu/HDDT BAN RA TAM THIEN NI 2023.xlsx',5,14)
peek('1. DU LIEU THO NGANH THUE/1.2. Hoa don dien tu/HDDT.xlsx',3,12)
peek('2. HO SO NNT CUNG CAP/2.5. Bang ke mua vao ban ra/TH HD MV.xlsx',4,12)
peek('3. DU LIEU BO SUNG & TRA CUU QLT/3.2. Danh ba trang thai NNT/Danh sach NCC.xlsx')
for f in glob.glob(B+'/1. DU LIEU THO NGANH THUE/1.1. To khai XML/**/*',recursive=True):
    r=os.path.relpath(f,B).replace(os.sep,'/')
    if os.path.isfile(f) and (('ToKhai_04/' in r) or 'SS-' in r or 'TONG HOP' in r or 'Thuyet' in r and r.endswith('xlsx')): peek(r,4)
for p in ['1. DU LIEU THO NGANH THUE/1.4. Tong hop danh sach NLD theo QTT TNCN/Tong_hop_NLD_QTT_TNCN.xlsx','1. DU LIEU THO NGANH THUE/1.4. Tong hop danh sach NLD theo QTT TNCN/Tong_hop_TNCN_va_danh_sach_NLD_3603698904.xlsx']: peek(p,3)
import hashlib
for p in ['ket-qua/cau-thanh/','4. KET QUA PHAN TICH/cau-thanh/']:
    wb=openpyxl.load_workbook(io.BytesIO(rd(p+'Tong_hop_HDDT_BangKe_3603698904_2020-2025.xlsx')),read_only=True,data_only=True)
    print(p,[(ws.title,sum(1 for r in ws.iter_rows(values_only=True) if r and r[0] is not None)) for ws in wb.worksheets], os.path.getmtime(lp(p+'Tong_hop_HDDT_BangKe_3603698904_2020-2025.xlsx')))
