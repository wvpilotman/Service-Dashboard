import base64
R='/tmp/fnt/node_modules/@fontsource/'
def f(fam,n,w,st='normal'): 
    b=base64.b64encode(open(f'{R}{n}/files/{n}-latin-{w}-{st}.woff2','rb').read()).decode()
    return f"@font-face{{font-family:'{fam}';font-weight:{w};font-style:{st};src:url(data:font/woff2;base64,{b}) format('woff2')}}"
F='\n'.join([f('P Script','pinyon-script',400),f('P Cover','instrument-serif',400),f('P Cover','instrument-serif',400,'italic'),f('P Serif','source-serif-4',400,'italic'),f('P Sans','montserrat',400),f('P Sans','montserrat',700)])
logo=open('/tmp/pam/logo.b64').read(); import re
home=open('/home/claude/Church Stream Dashboard/app/home.html',encoding='utf8').read()
hl=re.search(r'<img id="logo"[^>]*src="(data:[^"]+)"',home) or re.search(r'id="logo"[^>]*src="(data:image[^"]+)"',home)
s=open('/tmp/pam/pamphlet.src.html',encoding='utf8').read().replace('/*FONTS*/',F).replace('LOGO_DATA','data:image/png;base64,'+logo).replace('HEAD_LOGO',hl[1])
import json; W=json.load(open('/home/claude/brand/web.json')); s=s.replace('EDIFY_ICON',W['icon']).replace('EDIFY_SMALL',W['small']); open('/home/claude/Church Stream Dashboard/app/pamphlet.html','w',encoding='utf8').write(s); print(len(s))
