import re,sys
src=open(sys.argv[1],encoding='utf-8').read()
def esc(m):
    t=m.group(1)
    o=''.join(c if 32<=ord(c)<127 and c!='"' else ('""' if c=='"' else '\\u%04X'%ord(c)) for c in t)
    return 'WFPU("%s")'%o
out=re.sub('«(.*?)»',esc,src)
assert all(ord(c)<128 for c in out), [c for c in out if ord(c)>=128][:5]
open(sys.argv[2],'w',newline='\r\n',encoding='ascii').write(out)
