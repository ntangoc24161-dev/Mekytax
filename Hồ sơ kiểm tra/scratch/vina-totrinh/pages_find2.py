import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
import win32com.client as w
app = w.Dispatch("Word.Application"); app.Visible = False; app.DisplayAlerts = 0
doc = app.Documents.Open(sys.argv[1], ReadOnly=True, AddToRecentFiles=False, ConfirmConversions=False)
n = doc.Paragraphs.Count
hit = None
for i in range(1, n+1):
    if 'MST: 3602373999' in doc.Paragraphs(i).Range.Text:
        hit = i
print('word index:', hit, '/', n)
if hit:
    for i in range(max(1, hit-4), min(hit+45, n)+1):
        p = doc.Paragraphs(i)
        print(p.Range.Information(3), '|', i, '|', p.Range.Text.strip()[:62])
print("TOTAL PAGES:", doc.ComputeStatistics(2))
doc.Close(False); app.Quit()
