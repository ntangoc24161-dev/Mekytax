import re, shutil, win32com.client
from docx.shared import Pt, Cm, RGBColor
F=r'I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\1. CUNG CAP CONG AN NAM 2026'
D=F+r'\319. CV 6017-CA DONG NAI-CHUA XAC DINH'
REPLY=D+r'\TRA LOI CV 6017_CA DONG NAI_du thao.docx'
TT=D+r'\to trinh 6017.doc'
src=open('skills/tra-loi-cong-van/scripts/tao_du_thao_cv21295.py',encoding='utf-8').read()
# giữ phần thể thức của script mẫu, chỉ thay nội dung
head=src[:src.index('# --- 3. THAN BAI ---')]
sig=src[src.index('# --- 4. SIGNATURE TABLE'):src.index('# Save document')]
head=re.sub(r'target_path = r".*"','target_path = None',head)
head=head.replace('Đồng Nai, ngày       tháng       năm 2026','Trấn Biên, ngày       tháng       năm')
head=head.replace('"Số:          "','"Số:       /TCS3-KTr1"')
head=head.replace('p10.alignment = WD_ALIGN_PARAGRAPH.CENTER','p10.alignment = WD_ALIGN_PARAGRAPH.LEFT\np10.paragraph_format.left_indent = Cm(2)')
head=head.replace('V/v cung cấp thông tin, hồ sơ DN theo Công văn 21295/VPCQCSĐT(Đ1).','V/v xác minh XPVPHC về thuế theo Công văn số 6017/CSKT-Đ3')
head=head.replace('Kính gửi: Cơ quan Cảnh sát điều tra - Công an thành phố Hải Phòng','Kính gửi: Thuế thành phố Đồng Nai')
g={}; exec(head,g); doc=g['doc']; p=g['add_body_p']
def red(par,text):
    r=par.add_run(text); r.font.name='Times New Roman'; r.font.size=Pt(14); r.font.color.rgb=RGBColor(255,0,0); return r
def plain(par,text):
    r=par.add_run(text); r.font.name='Times New Roman'; r.font.size=Pt(14)
p("Thuế cơ sở 3 thành phố Đồng Nai nhận được Công văn số 12569/DON-KTr1 ngày 08/07/2026 của Thuế thành phố Đồng Nai về việc xác minh XPVPHC về thuế theo yêu cầu của Cơ quan Cảnh sát điều tra - Công an thành phố Đồng Nai tại Công văn số 6017/CSKT-Đ3 ngày 25/06/2026.")
p("Căn cứ dữ liệu quản lý thuế, Thuế cơ sở 3 thành phố Đồng Nai trả lời như sau:")
p("1. Ông Huỳnh Mộng Cường, sinh năm 1978, CCCD số 075078002890:",bold=True)
p("Mã số thuế của ông Huỳnh Mộng Cường không thuộc quyền quản lý của Thuế cơ sở 3 thành phố Đồng Nai, hiện do Thuế cơ sở 24 Thành phố Hồ Chí Minh quản lý. Đề nghị liên hệ Thuế cơ sở 24 Thành phố Hồ Chí Minh để được cung cấp thông tin về xử phạt vi phạm hành chính về thuế.")
p("2. Ông Phùng Văn Tới, sinh năm 1975, CCCD số 001075039679:",bold=True)
q=p("Ông Phùng Văn Tới có mã số thuế (thu nhập từ tiền lương, tiền công) "); red(q,"[CHƯA XÁC ĐỊNH]"); plain(q," do Thuế cơ sở 3 thành phố Đồng Nai quản lý.")
p("Từ ngày 01/01/2020 đến ngày 22/06/2026, ông Phùng Văn Tới chưa bị xử phạt vi phạm hành chính về thuế.")
p("3. Ông Phùng Tấn Nam, sinh năm 2004:",bold=True)
p("Số CCCD 001075039679 của ông Phùng Tấn Nam ghi tại Công văn số 6017/CSKT-Đ3 trùng với số CCCD của ông Phùng Văn Tới, do đó Thuế cơ sở 3 thành phố Đồng Nai chưa có căn cứ xác định mã số thuế và tình hình xử phạt vi phạm hành chính về thuế của ông Phùng Tấn Nam. Đề nghị Cơ quan Cảnh sát điều tra kiểm tra, cung cấp lại số CCCD để có cơ sở tra cứu.")
p("Thuế cơ sở 3 thành phố Đồng Nai báo cáo Thuế thành phố Đồng Nai để tổng hợp, trả lời Cơ quan Cảnh sát điều tra - Công an thành phố Đồng Nai./.")
sig=sig.replace('"- BLĐ thuế cơ sở 3 (để b/c);\n", ','').replace('KT1 (Tr)','KT1 (Ngọc)')
exec(sig,g); s=doc.sections[0]; s.top_margin=Cm(1.5); s.bottom_margin=Cm(1.0); doc.save(REPLY)

shutil.copy(F+r'\306. CV 44333-CA DONG NAI-KT1-dang trinh\to trinh.doc',TT)
w=win32com.client.DispatchEx('Word.Application'); w.Visible=False; w.DisplayAlerts=0
try:
    d=w.Documents.Open(TT,AddToRecentFiles=False)
    def sub(i,old,new):
        r=d.Paragraphs(i).Range
        assert r.Find.Execute(FindText=old,MatchCase=True), (i,old)
        r.Text=new
    sub(7,'cung cấp thông tin DN','xác minh XPVPHC về thuế')
    r=d.Paragraphs(9).Range; r.SetRange(r.Start,r.End-1)
    assert r.Find.Execute(FindText='Căn cứ')
    r.SetRange(r.Start,d.Paragraphs(9).Range.End-1)
    r.Text='Căn cứ Công văn số 12569/DON-KTr1 ngày 08/07/2026 của Thuế thành phố Đồng Nai và Công văn số 6017/CSKT-Đ3 ngày 25/06/2026 của Cơ quan Cảnh sát điều tra - Công an thành phố Đồng Nai về việc xác minh XPVPHC về thuế.'
    sub(11,'tỉnh Đồng Nai','thành phố Đồng Nai')
    for i in (12,19,29): sub(i,'năm 2026','năm')
    sub(17,'Lê Thị Mai','Nguyễn Thị Ánh Ngọc')
    sub(27,'Đồng ý','Nhất trí')
    d.Save()
    print('tt pages',d.ComputeStatistics(2))
    d.ExportAsFixedFormat(r'D:\SECOND BRAIN\javis-os\brains\Cung cấp thông tin công an\exports\cv6017\tt.pdf',17); d.Close(False)
    d=w.Documents.Open(REPLY,ReadOnly=True,AddToRecentFiles=False)
    print('reply pages',d.ComputeStatistics(2))
    d.ExportAsFixedFormat(r'D:\SECOND BRAIN\javis-os\brains\Cung cấp thông tin công an\exports\cv6017\reply.pdf',17); d.Close(False)
finally:
    w.Quit()
