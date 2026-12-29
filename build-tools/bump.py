# python3 bump.py 1.2.0  - sets the version everywhere it appears
import re,sys
v=sys.argv[1]; assert re.fullmatch(r'\d+\.\d+\.\d+',v); R='/home/claude/Church Stream Dashboard/'; I='/home/claude/installer/'
def sub(p,pairs):
    s=open(p,encoding='utf8',newline='').read()
    for a,b in pairs:
        s,n=re.subn(a,b,s); assert n,(p,a)
    open(p,'w',encoding='utf8',newline='').write(s)
V=r'\d+\.\d+\.\d+'
sub(R+'app/home.html',[(r'(<span id="ver">Version )'+V,r'\g<1>'+v)]); sub(R+'app/index.html',[(r'(<span id="ver">Version )'+V,r'\g<1>'+v)])
sub(R+'app/server.ps1',[(r"(\$Version\s*= ')"+V,r'\g<1>'+v)]); sub(R+'READ ME FIRST.txt',[(r'(?m)^(Version )'+V,r'\g<1>'+v)])
sub(I+'launcher.rc',[(r'\d+,\d+,\d+,0',v.replace('.',',')+',0'),(V+r'\.0',v+'.0')])
sub(I+'setup.nsi',[(r'(VIProductVersion )[\d.]+',r'\g<1>'+v+'.0'),(r'(FileVersion ")[\d.]+',r'\g<1>'+v+'.0'),(r'("DisplayVersion" ")[\d.]+',r'\g<1>'+v),(r'(Service Dashboard )'+V,r'\g<1>'+v),(r'(Service Dashboard Setup )'+V,r'\g<1>'+v)])
sub('/tmp/guide.py',[(r'(Version )'+V,r'\g<1>'+v)]); assert 'VERSION '+v in open(R+'Version history.txt').read(),'add it to the history'
print('version',v)
