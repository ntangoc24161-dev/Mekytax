import xml.etree.ElementTree as ET,sys,re
def leaves(path):
    t=ET.parse(path).getroot()
    out=[]
    for el in t.iter():
        if len(el)==0 and el.text and el.text.strip():
            out.append((el.tag.split('}')[-1], el.text.strip()))
    return out
if __name__=='__main__':
    for p in sys.argv[1:]:
        print('##',re.split(r'[\/]',p)[-1])
        for k,v in leaves(p):
            print(' ',k,'=',v[:90])
