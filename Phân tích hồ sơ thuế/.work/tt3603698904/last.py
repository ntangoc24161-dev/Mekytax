import os,csv,hashlib,shutil
exec(open('move.py',encoding='utf-8').read().split("R=json")[0])
K='4. KET QUA PHAN TICH/'
s=K+'ket-qua/Phan_tich_ho_so_cong_ty_PHUC_NGUYEN_TIEN_3603698904.xlsx'; d=K+'sao-luu/ban-cu/tu-4-ket-qua/'+os.path.basename(s)
os.makedirs(os.path.dirname(lp(d)),exist_ok=True); assert not os.path.exists(lp(d))
h=hashlib.md5(open(lp(s),'rb').read()).hexdigest(); os.rename(lp(s),lp(d)); os.rmdir(lp(K+'ket-qua'))
csv.writer(open('undo_log.csv','a',newline='',encoding='utf-8-sig' if False else 'utf-8')).writerow([s,d,'ket qua ban cu',h])
shutil.copyfile('undo_log.csv',lp(K+'sao-luu/nhat-ky-di-chuyen-20261127.csv'))
