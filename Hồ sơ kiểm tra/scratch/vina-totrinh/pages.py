import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
import win32com.client as w
app = w.Dispatch("Word.Application")
app.Visible = False
app.DisplayAlerts = 0
doc = app.Documents.Open(sys.argv[1], ReadOnly=True, AddToRecentFiles=False, ConfirmConversions=False)
lo = int(sys.argv[2]); hi = int(sys.argv[3])
for i in range(lo+1, hi+2):
    p = doc.Paragraphs(i)
    print(p.Range.Information(3), "|", i-1, "|", p.Range.Text.strip()[:45])
print("TOTAL PAGES:", doc.ComputeStatistics(2))
doc.Close(False)
app.Quit()
