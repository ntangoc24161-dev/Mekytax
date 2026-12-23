import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
import win32com.client as w
app = w.Dispatch("Word.Application"); app.Visible = False; app.DisplayAlerts = 0
doc = app.Documents.Open(sys.argv[1], ReadOnly=True, AddToRecentFiles=False, ConfirmConversions=False)
needle = sys.argv[2]; after = int(sys.argv[3])
n = doc.Paragraphs.Count
hit = None
for i in range(1, n+1):
    if needle in doc.Paragraphs(i).Range.Text:
        hit = i
print('word index:', hit, '/', n)
if hit:
    for i in range(hit, min(hit+after, n)+1):
        p = doc.Paragraphs(i)
        print(p.Range.Information(3), '|', i, '|', p.Range.Text.strip()[:60])
print("TOTAL PAGES:", doc.ComputeStatistics(2))
doc.Close(False); app.Quit()
