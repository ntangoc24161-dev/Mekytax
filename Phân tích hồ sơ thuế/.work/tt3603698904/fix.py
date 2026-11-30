s=open('peek.py',encoding='utf-8').read()
a=s.index('def lp(p)'); b=s.index('    if d[:2]')
new='''def lp(p): return chr(92)*2+'?'+chr(92)+os.path.abspath(B+'/'+p)
def rd(p): return open(lp(p),'rb').read()
def peek(p,n=6,w=8):
    try: d=rd(p)
    except Exception as e: print('## READ ERR',p,e); return
    print('## FILE',p,len(d),repr(d[:8]))
'''
open('peek.py','w',encoding='utf-8').write(s[:a]+new+s[b:])
