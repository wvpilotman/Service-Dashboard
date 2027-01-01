import base64,re
R='/tmp/fnt/node_modules/@fontsource/'
def f(fam,n,w): return f"@font-face{{font-family:'{fam}';font-weight:{w};src:url(data:font/woff2;base64,{base64.b64encode(open(f'{R}{n}/files/{n}-latin-{w}-normal.woff2','rb').read()).decode()}) format('woff2')}}"
home=open('/home/claude/Church Stream Dashboard/app/home.html',encoding='utf8').read(); hl=re.search(r'id="logo"[^>]*src="(data:image[^"]+)"',home)[1]
s=open('/tmp/sg/signs.src.html',encoding='utf8').read().replace('/*FONTS*/','\n'.join([f('S Fun','fredoka',600),f('S Sans','montserrat',700),f('S Sans','montserrat',400)])).replace('HEAD_LOGO',hl)
import json; W=json.load(open('/home/claude/brand/web.json')); s=s.replace('EDIFY_ICON',W['icon']).replace('EDIFY_SMALL',W['small']); open('/home/claude/Church Stream Dashboard/app/signs.html','w',encoding='utf8').write(s); print(len(s))
