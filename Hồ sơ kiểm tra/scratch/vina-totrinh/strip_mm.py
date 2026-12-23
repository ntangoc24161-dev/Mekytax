import sys, zipfile, re, shutil, os
src, dst = sys.argv[1], sys.argv[2]
zin = zipfile.ZipFile(src, 'r')
zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
for it in zin.infolist():
    data = zin.read(it.filename)
    if it.filename == 'word/settings.xml':
        txt = data.decode('utf-8')
        txt = re.sub(r'<w:mailMerge>.*?</w:mailMerge>', '', txt, flags=re.S)
        data = txt.encode('utf-8')
    if it.filename == 'word/_rels/settings.xml.rels':
        continue
    zout.writestr(it, data)
zout.close(); zin.close()
print("ok", dst)
