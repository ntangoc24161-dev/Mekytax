import sys,zipfile,shutil,os,re,urllib.parse
sys.stdout.reconfigure(encoding='utf-8')

PHOI=r"D:\SECOND BRAIN\javis-os\brains\Hồ sơ kiểm tra\templates\MAUTONG HOP.docx"
SO=r"G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\00. Theo doi chung\Danh sach kiem tra quyet toan pro.xlsm"
TABLE="'01_DA_BAN_HANH$'"

conn=("Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source="+SO+
 ";Mode=Read;Extended Properties=&quot;HDR=YES;IMEX=1;&quot;;Jet OLEDB:System database=&quot;&quot;;"
 "Jet OLEDB:Registry Path=&quot;&quot;;Jet OLEDB:Engine Type=37;Jet OLEDB:Database Locking Mode=0;"
 "Jet OLEDB:Global Partial Bulk Ops=2;Jet OLEDB:Global Bulk Transactions=1;"
 "Jet OLEDB:New Database Password=&quot;&quot;;Jet OLEDB:Create System Database=False;"
 "Jet OLEDB:Encrypt Database=False;Jet OLEDB:Don't Copy Locale on Compact=False;"
 "Jet OLEDB:Compact Without Replica Repair=False;Jet OLEDB:SFP=False;"
 "Jet OLEDB:Support Complex Data=False;Jet OLEDB:Bypass UserInfo Validation=False;"
 "Jet OLEDB:Limited DB Caching=False;Jet OLEDB:Bypass ChoiceField Validation=False")

mm=('<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/>'
    '<w:dataType w:val="native"/>'
    f'<w:connectString w:val="{conn}"/>'
    f'<w:query w:val="SELECT * FROM `{TABLE}` "/>'
    '<w:dataSource r:id="rId1"/><w:activeRecord w:val="1"/>'
    f'<w:odso><w:udl w:val="{conn}"/><w:table w:val="{TABLE}"/>'
    '<w:src r:id="rId2"/><w:colDelim w:val="9"/><w:type w:val="database"/><w:fHdr/>'
    '</w:odso></w:mailMerge>')

# Target URI cho rels
drive,rest=SO.split(':',1)
target="file:///"+drive+":"+rest.replace(' ','%20')
rels=('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
 f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource" Target="{target}" TargetMode="External"/>'
 f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource" Target="{target}" TargetMode="External"/>'
 '</Relationships>')

src=zipfile.ZipFile(PHOI)
items=[(i,src.read(i.filename)) for i in src.infolist()]
src.close()

out=[]
done=False
for info,data in items:
    if info.filename=='word/settings.xml':
        s=data.decode('utf-8')
        assert 'xmlns:r=' in s, "settings.xml thiếu namespace r"
        assert '<w:mailMerge' not in s, "phôi đã có mailMerge"
        assert '<w:defaultTabStop' in s, "không tìm thấy điểm chèn"
        s=s.replace('<w:defaultTabStop', mm+'<w:defaultTabStop',1)
        data=s.encode('utf-8'); done=True
    out.append((info,data))
assert done

tmp=PHOI+".tmp"
z=zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED)
for info,data in out:
    zi=zipfile.ZipInfo(info.filename,date_time=info.date_time)
    zi.compress_type=zipfile.ZIP_DEFLATED
    z.writestr(zi,data)
z.writestr('word/_rels/settings.xml.rels',rels)
z.close()
shutil.move(tmp,PHOI)
print("Đã nhúng mail merge vào phôi.")
print("Nguồn:",SO)
print("Bảng :",TABLE)
