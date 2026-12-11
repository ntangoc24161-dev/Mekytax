import win32com.client, sys
w=win32com.client.DispatchEx('Word.Application'); w.Visible=False; w.DisplayAlerts=0
try:
    for f in sys.argv[1:]:
        d=w.Documents.Open(f,ReadOnly=True,AddToRecentFiles=False)
        print('=====',f,'tables',d.Tables.Count,'pages',d.ComputeStatistics(2))
        for i,p in enumerate(d.Paragraphs,1):
            r=p.Range
            print(i,int(r.Information(12)),repr(r.Text))
        d.Close(False)
finally:
    w.Quit()
