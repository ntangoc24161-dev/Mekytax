import openpyxl,io,warnings,json,collections,datetime,re,itertools
warnings.filterwarnings('ignore')
exec(open('peek.py',encoding='utf-8').read().split('def peek')[0])
wb=openpyxl.load_workbook(io.BytesIO(rd('4. KET QUA PHAN TICH/cau-thanh/Tong_hop_HDDT_BangKe_3603698904_2020-2025.xlsx')),data_only=True)
def tbl(n):
    rows=list(wb[n].iter_rows(values_only=True)); h=rows[2]
    return [dict(zip(h,r)) for r in rows[3:] if any(v is not None for v in r)]
HM=tbl('HDDT_Mua_vao'); HB=tbl('HDDT_Ban_ra'); BM=tbl('Bang_ke_Mua_vao'); BB=tbl('Bang_ke_Ban_ra'); DT=tbl('Tong_hop_doi_tac')
def num(v):
    try: return float(v)
    except: return 0.0
