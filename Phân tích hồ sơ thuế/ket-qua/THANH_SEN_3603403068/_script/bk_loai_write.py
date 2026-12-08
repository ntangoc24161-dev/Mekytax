import sys,json,shutil,datetime,win32com.client as w
sys.stdout.reconfigure(encoding='utf-8')
F,J=sys.argv[1],sys.argv[2]
data=json.load(open(J,encoding='utf-8'))
bk=F.replace('Bang tinh.xlsx','Bang tinh_backup_before_bang_ke_loai_%s.xlsx'%datetime.datetime.now().strftime('%Y%m%d_%H%M%S'))
shutil.copy2(F,bk); print('backup',bk)
xl=w.DispatchEx('Excel.Application'); xl.Visible=False; xl.DisplayAlerts=False
try:
  wb=xl.Workbooks.Open(F)
  s1=wb.Worksheets('BANG KE KO HOP LE '); s2=wb.Worksheets('BANG KE KO HOP LE  (2)')
  print('A4:',s1.Range('A4').Value)
  s1.Name='BANG KE LOAI CPBH'; s2.Name='BANG KE LOAI QLDN'
  spec=[(s1,'CPBH','Loại chi phí: CHI PHÍ BÁN HÀNG (TK 641) - Năm 2024'),(s2,'QLDN','Loại chi phí: CHI PHÍ QUẢN LÝ DOANH NGHIỆP (TK 642) - Năm 2025')]
  qrow={}
  for ws,k,sub in spec:
    for a in ('A5','A6','B6','A7','B7'): ws.Range(a).MergeArea.UnMerge()
    ws.Range('A5:I5').Value=None; ws.Range('A5').Value=sub
    ws.Range('A5:I5').HorizontalAlignment=7  # center across selection
    ws.Range('A5').Font.Bold=True
    ws.Range('A6:I7').ClearContents()
    ws.Range('A6').Value='Người nộp thuế: CÔNG TY TNHH MÔI TRƯỜNG ĐÔ THỊ THÀNH SEN'
    ws.Range('A7').Value="Mã số thuế: 3603403068"
    ws.Range('A6:A7').Font.Bold=True; ws.Range('A6:A7').HorizontalAlignment=-4131
    rg=ws.Range('A12:XFD500'); rg.UnMerge(); rg.Clear()
    r=12; L=data[k]; years={}
    for x in L: years.setdefault(x['nam'],{}).setdefault(x['quy'],[]).append(x)
    yrows=[]
    for y in sorted(years):
      yr=r; yrows.append(yr); ws.Cells(r,1).Value='Năm %s'%y; r+=1; qrs=[]; stt=0
      for q in sorted(years[y]):
        qr=r; qrs.append(qr); qrow[(k,y,q)]=qr
        ws.Cells(r,1).Value='Quý %d/%s'%(q,y); r+=1; s=r
        for x in years[y][q]:
          stt+=1
          ws.Cells(r,1).Value=stt
          ws.Cells(r,2).NumberFormat='@'; ws.Cells(r,2).Value=x['so']
          d=datetime.datetime.strptime(x['ngay'],'%d/%m/%Y') if x['ngay'] else None
          if d: ws.Cells(r,3).Value=d; ws.Cells(r,3).NumberFormat='dd/mm/yyyy'
          ws.Cells(r,4).Value=x['ten']
          ws.Cells(r,5).NumberFormat='@'; ws.Cells(r,5).Value=x['mst']
          ws.Cells(r,6).Value=x['mh'] or '(Bảng kê không ghi mặt hàng)'
          ws.Cells(r,7).Value=float(x['tien']); ws.Cells(r,8).Value=float(x['thue'])
          note='%s ngày %s - %s'%(x['ct'],x['ngay_ct'],x['grp_s'])
          if x.get('ghichu'): note+='. '+x['ghichu']
          ws.Cells(r,9).Value=note
          r+=1
        ws.Cells(qr,7).Formula='=SUM(G%d:G%d)'%(s,r-1); ws.Cells(qr,8).Formula='=SUM(H%d:H%d)'%(s,r-1)
        ws.Range('A%d:I%d'%(qr,qr)).Font.Bold=True; ws.Range('A%d:I%d'%(qr,qr)).Font.Italic=True
      ws.Cells(yr,7).Formula='='+'+'.join('G%d'%q for q in qrs); ws.Cells(yr,8).Formula='='+'+'.join('H%d'%q for q in qrs)
      ws.Range('A%d:I%d'%(yr,yr)).Font.Bold=True
    tr=r; ws.Cells(tr,1).Value='TỔNG CỘNG'
    ws.Cells(tr,7).Formula='='+'+'.join('G%d'%y for y in yrows); ws.Cells(tr,8).Formula='='+'+'.join('H%d'%y for y in yrows)
    ws.Range('A%d:I%d'%(tr,tr)).Font.Bold=True
    t=ws.Range('A12:I%d'%tr)
    t.Font.Name='Times New Roman'; t.Font.Size=12
    for b in (7,8,9,10,11,12): t.Borders(b).LineStyle=1; t.Borders(b).Weight=2
    t.VerticalAlignment=-4108; ws.Range('D12:D%d'%tr).WrapText=True; ws.Range('F12:F%d'%tr).WrapText=True; ws.Range('I12:I%d'%tr).WrapText=True
    ws.Range('A12:A%d'%tr).HorizontalAlignment=-4108; ws.Range('B12:C%d'%tr).HorizontalAlignment=-4108; ws.Range('E12:E%d'%tr).HorizontalAlignment=-4108
    ws.Range('G12:H%d'%tr).NumberFormat='#,##0'
    ws.Columns('I').ColumnWidth=60
    sr=tr+2
    ws.Cells(sr,1).Value='GIÁM ĐỐC'; ws.Cells(sr,5).Value='ĐOÀN KIỂM TRA'
    ws.Cells(sr+1,5).Value='Thành viên'; ws.Cells(sr+1,7).Value='Trưởng đoàn'
    s=ws.Range('A%d:I%d'%(sr,sr+1)); s.Font.Name='Times New Roman'; s.Font.Size=12; s.Font.Bold=True
    ws.Range('A12:I%d'%tr).Rows.AutoFit()
    print(k,'rows 12..%d'%tr,'total row',tr)
  tp=wb.Worksheets('TINH PHAT + CHAM NOP (C T)')
  for a in ('C9','C11','C39','C41'): print('clear',a,tp.Range(a).Formula); tp.Range(a).ClearContents()
  cu=wb.Worksheets('TINH PHAT + CHAM NOP (CU)'); print('clear CU E15',cu.Range('E15').Formula); cu.Range('E15').ClearContents()
  tp.Range('C59').Formula="='BANG KE LOAI CPBH'!H%d"%qrow[('CPBH',2024,2)]
  for q,row in zip((1,2,3,4),(63,64,65,66)): tp.Range('C%d'%row).Formula="='BANG KE LOAI QLDN'!H%d"%qrow[('QLDN',2025,q)]
  xl.CalculateFull()
  for a in ('C57','C59','C62','C63','C64','C65','C66','C67','N67','Q67'): print(a,tp.Range(a).Formula,tp.Range(a).Value)
  d=wb.Worksheets('DTCHEP'); print('DTCHEP E313',d.Range('E313').Value,'E344',d.Range('E344').Value,'D355',d.Range('D355').Value)
  wb.Save(); wb.Close(True)
finally:
  xl.Quit()
